function getFinanceContext_(forceRefresh) {
  if (!forceRefresh && FINANCE_AI_CONTEXT_CACHE_) {
    return FINANCE_AI_CONTEXT_CACHE_;
  }
  const ss = getFinanceSpreadsheet_();

  const accountsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.ACCOUNTS
    );

  const cardsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.CARDS
    );

  const categoriesSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.CATEGORIES
    );

  const categoryRulesSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.CATEGORY_RULES
    );

  const accounts = [];
  const accountDetails = [];

  if (
    accountsSheet &&
    accountsSheet.getLastRow() >= 2
  ) {
    const values =
      accountsSheet
        .getRange(
          2,
          1,
          accountsSheet.getLastRow() - 1,
          6
        )
        .getValues();

    values.forEach(row => {
      const active =
        normalizarTexto_(row[3]);

      if (
        row[0] &&
        active !== 'nao'
      ) {
        const detail = {
          nome: String(row[0]),
          tipo: String(row[1] || ''),
          instituicao: String(row[2] || ''),
          saldoInicial: Number(row[4] || 0),
          dataSaldoInicial:
            row[5] instanceof Date
              ? row[5]
              : null
        };

        accounts.push(detail.nome);
        accountDetails.push(detail);
      }
    });
  }

  const cards = [];

  if (
    cardsSheet &&
    cardsSheet.getLastRow() >= 2
  ) {
    const values =
      cardsSheet
        .getRange(
          2,
          1,
          cardsSheet.getLastRow() - 1,
          7
        )
        .getValues();

    values.forEach(row => {
      const active =
        normalizarTexto_(row[6]);

      if (
        row[0] &&
        active !== 'nao'
      ) {
        cards.push({
          nome: String(row[0]),
          instituicao: String(row[1] || ''),
          contaVinculada: String(row[2] || ''),
          limite: Number(row[3] || 0),
          fechamento: Number(row[4] || 0),
          vencimento: Number(row[5] || 0)
        });
      }
    });
  }

  const categories = [];
  const categoryDetails = [];
  const categoriesByType = {
    receita: [],
    despesa: [],
    transferencia: []
  };

  if (
    categoriesSheet &&
    categoriesSheet.getLastRow() >= 2
  ) {
    const values =
      categoriesSheet
        .getRange(
          2,
          1,
          categoriesSheet.getLastRow() - 1,
          4
        )
        .getValues();

    values.forEach(row => {
      const active =
        normalizarTexto_(row[2]);

      if (
        row[1] &&
        active !== 'nao'
      ) {
        const nome = String(row[1]).trim();
        const tipo = String(row[0] || '').trim();
        const tipoNorm = normalizarTexto_(tipo);
        const palavrasChave = String(row[3] || '')
          .split(',')
          .map(item => item.trim())
          .filter(Boolean);

        categories.push(nome);
        categoryDetails.push({
          tipo: tipo,
          tipoNormalizado: tipoNorm,
          nome: nome,
          palavrasChave: palavrasChave
        });

        if (tipoNorm === 'receita') {
          categoriesByType.receita.push(nome);
        } else if (tipoNorm === 'despesa') {
          categoriesByType.despesa.push(nome);
        } else if (tipoNorm === 'transferencia') {
          categoriesByType.transferencia.push(nome);
        }
      }
    });
  }

  const categoryRules = [];

  if (
    categoryRulesSheet &&
    categoryRulesSheet.getLastRow() >= 2
  ) {
    const values =
      categoryRulesSheet
        .getRange(
          2,
          1,
          categoryRulesSheet.getLastRow() - 1,
          4
        )
        .getValues();

    values.forEach((row, index) => {
      const prioridade =
        Number(row[0] || 0);

      const textoContem =
        String(row[1] || '').trim();

      const categoria =
        String(row[2] || '').trim();

      const ativa =
        normalizarTexto_(row[3]);

      if (
        textoContem &&
        categoria &&
        ativa !== 'nao'
      ) {
        categoryRules.push({
          prioridade:
            Number.isFinite(prioridade)
              ? prioridade
              : 0,
          textoContem: textoContem,
          categoria: categoria,
          linha: index + 2
        });
      }
    });
  }

  FINANCE_AI_CONTEXT_CACHE_ = {
    accounts,
    accountDetails,
    cards,
    categories,
    categoryDetails,
    categoriesByType,
    categoryRules
  };
  return FINANCE_AI_CONTEXT_CACHE_;
}

function registrarCompraCredito_(sheet, tx, textoOriginal, card) {
  if (!card) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Nao foi possivel identificar o cartao usado.',
      transacao: tx
    };
  }

  const totalParcelas =
    Math.max(
      1,
      Number(tx.parcelas || 1)
    );

  const dataCompra =
    parseIsoDate_(tx.data);

  const primeiroVencimento =
    calcularPrimeiroVencimento_(
      dataCompra,
      card
    );

  const valores =
    dividirValorEmParcelas_(
      Number(tx.valor),
      totalParcelas
    );

  const grupoParcelamento =
    totalParcelas > 1
      ? Utilities.getUuid()
      : '';

  const rows = [];

  for (let i = 0; i < totalParcelas; i++) {
    const numeroParcela = i + 1;

    const dataParcela =
      adicionarMesesNoVencimento_(
        primeiroVencimento,
        i,
        Number(card.vencimento)
      );

    const descricaoParcela =
      totalParcelas > 1
        ? tx.descricao +
          ' (' +
          numeroParcela +
          '/' +
          totalParcelas +
          ')'
        : tx.descricao;

    const observacaoParcela = [
      tx.observacao || '',
      totalParcelas > 1
        ? 'Parcela ' +
          numeroParcela +
          '/' +
          totalParcelas
        : 'Compra no credito'
    ]
      .filter(Boolean)
      .join(' | ');

    rows.push([
      Utilities.getUuid(),
      dataParcela,
      safeText_('Despesa'),
      safeText_(descricaoParcela),
      safeText_(tx.categoria),
      valores[i],
      safeText_(tx.conta || 'Nao informado'),
      safeText_('Credito'),
      safeText_(tx.cartao || ''),
      totalParcelas,
      safeText_(observacaoParcela),
      safeText_(textoOriginal),
      new Date(),
      numeroParcela,
      grupoParcelamento,
      dataCompra,
      safeText_(tx.favorecido || '')
    ]);
  }

  const primeiraLinha =
    sheet.getLastRow() + 1;

  sheet
    .getRange(
      primeiraLinha,
      1,
      rows.length,
      rows[0].length
    )
    .setValues(rows);

  for (let i = 0; i < rows.length; i++) {
    formatarLinhaTransacao_(
      sheet,
      primeiraLinha + i
    );
  }

  const ultimaLinha =
    primeiraLinha + rows.length - 1;

  const totalFormatado =
    Number(tx.valor)
      .toFixed(2)
      .replace('.', ',');

  const primeiraDataFormatada =
    Utilities.formatDate(
      primeiroVencimento,
      FINANCE_AI.TIMEZONE,
      'dd/MM/yyyy'
    );

  const mensagem =
    totalParcelas > 1
      ? 'Compra parcelada registrada · R$ ' +
        totalFormatado +
        ' · ' +
        totalParcelas +
        ' parcelas · Cartao: ' +
        tx.cartao +
        ' · primeira parcela em ' +
        primeiraDataFormatada
      : 'Compra no credito registrada · R$ ' +
        totalFormatado +
        ' · Cartao: ' +
        tx.cartao +
        ' · fatura em ' +
        primeiraDataFormatada;

  atualizarResumoFinanceiro_();

  return {
    ok: true,
    mensagem: mensagem + (tx.favorecido ? ' · Favorecido: ' + tx.favorecido : ''),
    transacao: tx,
    primeiraLinha: primeiraLinha,
    ultimaLinha: ultimaLinha,
    parcelasGeradas: totalParcelas
  };
}

function dividirValorEmParcelas_(valorTotal, quantidade) {
  const totalCentavos =
    Math.round(
      Number(valorTotal) * 100
    );

  const base =
    Math.floor(
      totalCentavos / quantidade
    );

  const resto =
    totalCentavos % quantidade;

  const valores = [];

  for (let i = 0; i < quantidade; i++) {
    const centavos =
      base +
      (i < resto ? 1 : 0);

    valores.push(
      centavos / 100
    );
  }

  return valores;
}

function calcularPrimeiroVencimento_(dataCompra, card) {
  const fechamento =
    Number(card.fechamento);

  const vencimento =
    Number(card.vencimento);

  // Se fechamento/vencimento ainda não estiverem cadastrados,
  // usa o mesmo dia da compra no mês seguinte como fallback.
  if (
    !Number.isInteger(fechamento) ||
    fechamento < 1 ||
    fechamento > 31 ||
    !Number.isInteger(vencimento) ||
    vencimento < 1 ||
    vencimento > 31
  ) {
    return dataComDiaSeguro_(
      dataCompra.getFullYear(),
      dataCompra.getMonth() + 1,
      dataCompra.getDate()
    );
  }

  const fechamentoMesCompra =
    dataComDiaSeguro_(
      dataCompra.getFullYear(),
      dataCompra.getMonth(),
      fechamento
    );

  let mesFechamento =
    dataCompra.getMonth();

  let anoFechamento =
    dataCompra.getFullYear();

  // Compra depois do fechamento cai no ciclo seguinte.
  if (
    dataCompra.getTime() >
    fechamentoMesCompra.getTime()
  ) {
    mesFechamento += 1;

    if (mesFechamento > 11) {
      mesFechamento = 0;
      anoFechamento += 1;
    }
  }

  // Se o vencimento ocorre antes (ou no mesmo dia) do fechamento,
  // ele pertence ao mês seguinte.
  let mesVencimento =
    mesFechamento +
    (vencimento <= fechamento ? 1 : 0);

  let anoVencimento =
    anoFechamento;

  while (mesVencimento > 11) {
    mesVencimento -= 12;
    anoVencimento += 1;
  }

  return dataComDiaSeguro_(
    anoVencimento,
    mesVencimento,
    vencimento
  );
}

function adicionarMesesNoVencimento_(dataBase, meses, diaVencimento) {
  const baseMonth =
    dataBase.getMonth() + meses;

  let ano =
    dataBase.getFullYear() +
    Math.floor(baseMonth / 12);

  let mes =
    baseMonth % 12;

  if (mes < 0) {
    mes += 12;
    ano -= 1;
  }

  const dia =
    Number.isInteger(diaVencimento) &&
    diaVencimento >= 1 &&
    diaVencimento <= 31
      ? diaVencimento
      : dataBase.getDate();

  return dataComDiaSeguro_(
    ano,
    mes,
    dia
  );
}

function dataComDiaSeguro_(ano, mesZeroBased, dia) {
  let anoAjustado = ano;
  let mesAjustado = mesZeroBased;

  while (mesAjustado > 11) {
    mesAjustado -= 12;
    anoAjustado += 1;
  }

  while (mesAjustado < 0) {
    mesAjustado += 12;
    anoAjustado -= 1;
  }

  const ultimoDiaMes =
    new Date(
      anoAjustado,
      mesAjustado + 1,
      0
    ).getDate();

  return new Date(
    anoAjustado,
    mesAjustado,
    Math.min(
      Math.max(1, Number(dia || 1)),
      ultimoDiaMes
    ),
    12,
    0,
    0
  );
}

function formatarLinhaTransacao_(sheet, rowIndex) {
  sheet
    .getRange(rowIndex, 2)
    .setNumberFormat('dd/MM/yyyy');

  sheet
    .getRange(rowIndex, 6)
    .setNumberFormat('R$ #,##0.00');

  sheet
    .getRange(rowIndex, 13)
    .setNumberFormat('dd/MM/yyyy HH:mm');

  sheet
    .getRange(rowIndex, 16)
    .setNumberFormat('dd/MM/yyyy');
}

function atualizarResumoFinanceiro() {
  atualizarResumoFinanceiro_();

  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    'Saldos, faturas, orcamentos, assinaturas e metas atualizados.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function atualizarResumoFinanceiro_() {
  corrigirFormulasLocalidade_();
  sincronizarAssinaturasRecorrencias_();
  atualizarSaldos_();
  atualizarFaturas_();
  atualizarOrcamentos_();
  atualizarResumoAssinaturas_();
  atualizarResumoMetas_();
  atualizarAnalises_();
  atualizarPadroes_();
  atualizarPrevisoes_();
  atualizarInsights_();
  sincronizarCentralAlertasV42_();
  atualizarDashboardV2_();
}

function movimentoAnteriorDataSaldoInicial_(dataMovimento, dataSaldoInicial) {
  if (
    !(dataMovimento instanceof Date) ||
    !(dataSaldoInicial instanceof Date)
  ) {
    return false;
  }

  const referencia =
    new Date(
      dataSaldoInicial.getFullYear(),
      dataSaldoInicial.getMonth(),
      dataSaldoInicial.getDate(),
      0,
      0,
      0,
      0
    );

  return (
    dataMovimento.getTime() <
    referencia.getTime()
  );
}

function atualizarSaldos_() {
  const ss = getFinanceSpreadsheet_();

  const balancesSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.BALANCES
    );

  configurarSaldos_(balancesSheet);

  const context =
    getFinanceContext_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  const paymentsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.CARD_PAYMENTS
    );

  const transfersSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSFERS
    );

  let transactions = [];
  let payments = [];
  let transfers = [];

  if (
    txSheet &&
    txSheet.getLastRow() >= 2
  ) {
    transactions =
      txSheet
        .getRange(
          2,
          1,
          txSheet.getLastRow() - 1,
          16
        )
        .getValues();
  }

  if (
    paymentsSheet &&
    paymentsSheet.getLastRow() >= 2
  ) {
    payments =
      paymentsSheet
        .getRange(
          2,
          1,
          paymentsSheet.getLastRow() - 1,
          8
        )
        .getValues();
  }

  if (
    transfersSheet &&
    transfersSheet.getLastRow() >= 2
  ) {
    transfers =
      transfersSheet
        .getRange(
          2,
          1,
          transfersSheet.getLastRow() - 1,
          8
        )
        .getValues();
  }

  const rows =
    context.accountDetails.map(account => {
      const contaNorm =
        normalizarTexto_(account.nome);

      let receitas = 0;
      let despesasImediatas = 0;
      let pagamentosFatura = 0;
      let transferenciasRecebidas = 0;
      let transferenciasEnviadas = 0;

      transactions.forEach(row => {
        const data =
          row[1] instanceof Date
            ? row[1]
            : null;

        if (!data) {
          return;
        }

        if (
          movimentoAnteriorDataSaldoInicial_(
            data,
            account.dataSaldoInicial
          )
        ) {
          return;
        }

        const tipo =
          String(row[2] || '');

        const valor =
          Number(row[5] || 0);

        const conta =
          normalizarTexto_(row[6]);

        const meio =
          String(row[7] || '');

        if (
          conta !== contaNorm ||
          !Number.isFinite(valor) ||
          valor <= 0
        ) {
          return;
        }

        if (tipo === 'Receita') {
          receitas += valor;
          return;
        }

        if (
          tipo === 'Despesa' &&
          meio !== 'Credito'
        ) {
          despesasImediatas += valor;
        }
      });

      payments.forEach(row => {
        const data =
          row[1] instanceof Date
            ? row[1]
            : null;

        const conta =
          normalizarTexto_(row[3]);

        const valor =
          Number(row[5] || 0);

        if (
          !data ||
          conta !== contaNorm ||
          !Number.isFinite(valor) ||
          valor <= 0
        ) {
          return;
        }

        if (
          movimentoAnteriorDataSaldoInicial_(
            data,
            account.dataSaldoInicial
          )
        ) {
          return;
        }

        pagamentosFatura += valor;
      });

      transfers.forEach(row => {
        const data =
          row[1] instanceof Date
            ? row[1]
            : null;

        const origem =
          normalizarTexto_(row[2]);

        const destino =
          normalizarTexto_(row[3]);

        const valor =
          Number(row[4] || 0);

        if (
          !data ||
          !Number.isFinite(valor) ||
          valor <= 0
        ) {
          return;
        }

        if (
          movimentoAnteriorDataSaldoInicial_(
            data,
            account.dataSaldoInicial
          )
        ) {
          return;
        }

        if (origem === contaNorm) {
          transferenciasEnviadas += valor;
        }

        if (destino === contaNorm) {
          transferenciasRecebidas += valor;
        }
      });

      const saldoCalculado =
        Number(account.saldoInicial || 0) +
        receitas -
        despesasImediatas -
        pagamentosFatura +
        transferenciasRecebidas -
        transferenciasEnviadas;

      return [
        account.nome,
        Number(account.saldoInicial || 0),
        receitas,
        despesasImediatas,
        pagamentosFatura,
        transferenciasRecebidas,
        transferenciasEnviadas,
        saldoCalculado,
        account.dataSaldoInicial || ''
      ];
    });

  if (rows.length) {
    balancesSheet
      .getRange(
        2,
        1,
        rows.length,
        rows[0].length
      )
      .setValues(rows);
  }
}

function atualizarFaturas_() {
  const ss = getFinanceSpreadsheet_();

  const invoicesSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.INVOICES
    );

  configurarFaturas_(invoicesSheet);

  const faturas =
    calcularFaturas_();

  if (!faturas.length) {
    return;
  }

  const rows =
    faturas
      .sort((a, b) => {
        return (
          a.vencimento.getTime() -
          b.vencimento.getTime()
        );
      })
      .map(item => [
        item.cartao,
        item.competencia,
        item.vencimento,
        item.valorPrevisto,
        item.valorPago,
        item.saldo,
        item.status,
        item.lancamentos,
        item.ultimoPagamento || ''
      ]);

  invoicesSheet
    .getRange(
      2,
      1,
      rows.length,
      rows[0].length
    )
    .setValues(rows);
}

function calcularFaturas_() {
  const ss =
    getFinanceSpreadsheet_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  const paymentsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.CARD_PAYMENTS
    );

  const groups = {};

  if (
    txSheet &&
    txSheet.getLastRow() >= 2
  ) {
    const values =
      txSheet
        .getRange(
          2,
          1,
          txSheet.getLastRow() - 1,
          16
        )
        .getValues();

    values.forEach(row => {
      const data =
        row[1] instanceof Date
          ? row[1]
          : null;

      const valor =
        Number(row[5] || 0);

      const meio =
        String(row[7] || '');

      const cartao =
        String(row[8] || '').trim();

      if (
        !data ||
        meio !== 'Credito' ||
        !cartao ||
        !Number.isFinite(valor) ||
        valor <= 0
      ) {
        return;
      }

      const competencia =
        Utilities.formatDate(
          data,
          FINANCE_AI.TIMEZONE,
          'yyyy-MM'
        );

      const key =
        normalizarTexto_(cartao) +
        '|' +
        competencia;

      if (!groups[key]) {
        groups[key] = {
          cartao: cartao,
          competencia: competencia,
          vencimento: data,
          valorPrevisto: 0,
          valorPago: 0,
          saldo: 0,
          status: 'Em aberto',
          lancamentos: 0,
          ultimoPagamento: null
        };
      }

      groups[key].valorPrevisto += valor;
      groups[key].lancamentos += 1;

      if (
        data.getTime() <
        groups[key].vencimento.getTime()
      ) {
        groups[key].vencimento = data;
      }
    });
  }

  if (
    paymentsSheet &&
    paymentsSheet.getLastRow() >= 2
  ) {
    const payments =
      paymentsSheet
        .getRange(
          2,
          1,
          paymentsSheet.getLastRow() - 1,
          8
        )
        .getValues();

    payments.forEach(row => {
      const dataPagamento =
        row[1] instanceof Date
          ? row[1]
          : null;

      const cartao =
        String(row[2] || '').trim();

      const competencia =
        String(row[4] || '').trim();

      const valor =
        Number(row[5] || 0);

      if (
        !dataPagamento ||
        !cartao ||
        !competencia ||
        !Number.isFinite(valor) ||
        valor <= 0
      ) {
        return;
      }

      const key =
        normalizarTexto_(cartao) +
        '|' +
        competencia;

      // Pagamento só é associado a uma fatura que exista.
      if (!groups[key]) {
        return;
      }

      groups[key].valorPago += valor;

      if (
        !groups[key].ultimoPagamento ||
        dataPagamento.getTime() >
        groups[key].ultimoPagamento.getTime()
      ) {
        groups[key].ultimoPagamento =
          dataPagamento;
      }
    });
  }

  return Object.values(groups)
    .map(item => {
      item.valorPrevisto =
        Math.round(
          item.valorPrevisto * 100
        ) / 100;

      item.valorPago =
        Math.round(
          item.valorPago * 100
        ) / 100;

      item.saldo =
        Math.max(
          0,
          Math.round(
            (item.valorPrevisto - item.valorPago) * 100
          ) / 100
        );

      if (
        item.valorPago > 0 &&
        item.saldo <= 0.005
      ) {
        item.status = 'Paga';
      } else if (item.valorPago > 0) {
        item.status = 'Parcial';
      } else {
        item.status = 'Em aberto';
      }

      return item;
    });
}

function atualizarOrcamentos_() {
  const ss = getFinanceSpreadsheet_();

  const budgetsSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.BUDGETS
    );

  const summarySheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.BUDGET_SUMMARY
    );

  configurarOrcamentos_(budgetsSheet);

  if (
    summarySheet.getLastRow() === 0 ||
    summarySheet.getRange('A1').getValue() !==
      'Finance AI Lite - Acompanhamento de Orcamentos'
  ) {
    configurarResumoOrcamentos_(summarySheet);
  }

  let referenceDate =
    summarySheet
      .getRange('B3')
      .getValue();

  if (!(referenceDate instanceof Date)) {
    referenceDate =
      new Date(
        new Date().getFullYear(),
        new Date().getMonth(),
        1,
        12,
        0,
        0
      );

    summarySheet
      .getRange('B3')
      .setValue(referenceDate);
  }

  const startDate =
    new Date(
      referenceDate.getFullYear(),
      referenceDate.getMonth(),
      1,
      0,
      0,
      0
    );

  const endDate =
    new Date(
      referenceDate.getFullYear(),
      referenceDate.getMonth() + 1,
      1,
      0,
      0,
      0
    );

  const budgets = [];

  if (budgetsSheet.getLastRow() >= 2) {
    const values =
      budgetsSheet
        .getRange(
          2,
          1,
          budgetsSheet.getLastRow() - 1,
          3
        )
        .getValues();

    values.forEach(row => {
      const categoria =
        String(row[0] || '').trim();

      const limite =
        Number(row[1] || 0);

      const ativo =
        normalizarTexto_(row[2]);

      if (
        categoria &&
        ativo !== 'nao'
      ) {
        budgets.push({
          categoria: categoria,
          limite:
            Number.isFinite(limite)
              ? limite
              : 0
        });
      }
    });
  }

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  let transactions = [];

  if (
    txSheet &&
    txSheet.getLastRow() >= 2
  ) {
    transactions =
      txSheet
        .getRange(
          2,
          1,
          txSheet.getLastRow() - 1,
          16
        )
        .getValues();
  }

  const gastoPorCategoria = {};

  transactions.forEach(row => {
    const data =
      row[1] instanceof Date
        ? row[1]
        : null;

    const tipo =
      String(row[2] || '');

    const categoria =
      String(row[4] || '').trim();

    const valor =
      Number(row[5] || 0);

    if (
      !data ||
      tipo !== 'Despesa' ||
      !categoria ||
      !Number.isFinite(valor) ||
      valor <= 0
    ) {
      return;
    }

    if (
      data.getTime() < startDate.getTime() ||
      data.getTime() >= endDate.getTime()
    ) {
      return;
    }

    const key =
      normalizarTexto_(categoria);

    gastoPorCategoria[key] =
      (gastoPorCategoria[key] || 0) +
      valor;
  });

  if (summarySheet.getLastRow() >= 6) {
    summarySheet
      .getRange(
        6,
        1,
        summarySheet.getLastRow() - 5,
        6
      )
      .clearContent();
  }

  const rows =
    budgets.map(item => {
      const gasto =
        Math.round(
          (gastoPorCategoria[
            normalizarTexto_(item.categoria)
          ] || 0) * 100
        ) / 100;

      const restante =
        Math.round(
          (item.limite - gasto) * 100
        ) / 100;

      const uso =
        item.limite > 0
          ? gasto / item.limite
          : 0;

      let status = 'Sem limite';

      if (item.limite > 0) {
        if (gasto > item.limite) {
          status = 'Acima do limite';
        } else if (uso >= 0.9) {
          status = 'Atencao';
        } else {
          status = 'Dentro do limite';
        }
      }

      return [
        item.categoria,
        item.limite,
        gasto,
        restante,
        uso,
        status
      ];
    });

  if (rows.length) {
    summarySheet
      .getRange(
        6,
        1,
        rows.length,
        6
      )
      .setValues(rows);

    summarySheet
      .getRange(
        6,
        2,
        rows.length,
        3
      )
      .setNumberFormat('R$ #,##0.00');

    summarySheet
      .getRange(
        6,
        5,
        rows.length,
        1
      )
      .setNumberFormat('0.0%');
  }
}



function testarCategoriasServicosRC3F33(silencioso) {
  const context = {
    categories: [
      'Assinaturas',
      'Saude',
      'Compras',
      'Transporte',
      'Alimentacao'
    ],
    categoryRules: [
      {
        prioridade: 100,
        textoContem: 'carrefour',
        categoria: 'Alimentacao'
      },
      {
        prioridade: 100,
        textoContem: 'soundcloud',
        categoria: 'Transporte'
      }
    ]
  };

  const assinaturas = [
    { servico: 'SoundCloud', categoria: 'Assinaturas', status: 'Ativa' },
    { servico: 'YouTube Premium', categoria: 'Assinaturas', status: 'Ativa' },
    { servico: 'Smart Fit', categoria: 'Saude', status: 'Ativa' },
    { servico: 'Servico Pausado', categoria: 'Assinaturas', status: 'Pausada' }
  ];

  const testes = [];
  const add = (id, condicao, detalhe) => testes.push({
    id: id,
    ok: Boolean(condicao),
    detalhe: detalhe
  });

  const soundcloud =
    aplicarPoliticaCategoriaRC3F36_(
      {
        descricao: 'SoundCloud RC3 QA 4',
        categoria: 'Transporte',
        observacao: ''
      },
      'Gastei no SoundCloud RC3 QA 4 no cartao Carrefour',
      context,
      assinaturas
    );

  add(
    'CAT-F36-01',
    soundcloud.ok &&
    soundcloud.transacao.categoria === 'Assinaturas',
    'servico conhecido evita conflito entre regras'
  );

  add(
    'CAT-F36-02',
    Boolean(soundcloud.assinaturaAplicada) &&
    soundcloud.assinaturaAplicada.servico === 'SoundCloud',
    'SoundCloud foi reconhecido pelo catalogo'
  );

  add(
    'CAT-F36-03',
    soundcloud.transacao.observacao.includes(
      'Categoria definida por servico conhecido: "SoundCloud"'
    ),
    'origem deterministica registrada'
  );

  const youtube =
    aplicarPoliticaCategoriaRC3F36_(
      { descricao: 'YouTube Premium', categoria: 'Compras' },
      'YouTube Premium',
      context,
      assinaturas
    );

  add(
    'CAT-F36-04',
    youtube.ok &&
    youtube.transacao.categoria === 'Assinaturas',
    'YouTube Premium usa catalogo'
  );

  const smartfit =
    aplicarPoliticaCategoriaRC3F36_(
      { descricao: 'Smart Fit', categoria: 'Compras' },
      'Smart Fit',
      context,
      assinaturas
    );

  add(
    'CAT-F36-05',
    smartfit.ok &&
    smartfit.transacao.categoria === 'Saude',
    'Smart Fit usa categoria cadastrada'
  );

  const desconhecido =
    aplicarPoliticaCategoriaRC3F36_(
      { descricao: 'Mercado RC3', categoria: 'Compras' },
      'Mercado RC3 no cartao Carrefour',
      context,
      assinaturas
    );

  add(
    'CAT-F36-06',
    desconhecido.ok &&
    desconhecido.transacao.categoria === 'Alimentacao',
    'servico desconhecido continua usando RegrasCategorias'
  );

  const pausado =
    aplicarPoliticaCategoriaRC3F36_(
      { descricao: 'Servico Pausado', categoria: 'Compras' },
      'Servico Pausado',
      {
        categories: context.categories,
        categoryRules: []
      },
      assinaturas
    );

  add(
    'CAT-F36-07',
    pausado.ok &&
    pausado.transacao.categoria === 'Compras',
    'assinatura inativa nao ganha prioridade'
  );

  const categoriaInvalida =
    aplicarPoliticaCategoriaRC3F36_(
      { descricao: 'SoundCloud', categoria: 'Transporte' },
      'SoundCloud',
      {
        categories: ['Transporte'],
        categoryRules: []
      },
      assinaturas
    );

  add(
    'CAT-F36-08',
    !categoriaInvalida.ok,
    'categoria da assinatura precisa existir'
  );

  const fraseReal =
    aplicarPoliticaCategoriaRC3F36_(
      {
        descricao: 'SoundCloud RC3 QA 5',
        categoria: 'Transporte',
        meioPagamento: 'Credito',
        observacao: ''
      },
      'Gastei R$ 28,99 no SoundCloud RC3 QA 5 em 03/10/2026 no credito',
      context,
      assinaturas
    );

  add(
    'CAT-F36-09',
    fraseReal.ok &&
    fraseReal.transacao.categoria === 'Assinaturas',
    'frase real no credito termina em Assinaturas'
  );

  const aprovados =
    testes.filter(item => item.ok).length;

  const falhas =
    testes.filter(item => !item.ok);

  const detalhes =
    falhas.length
      ? '\n\nFalhas:\n' +
        falhas.map(item =>
          item.id + ' - ' + item.detalhe
        ).join('\n')
      : '';

  if (!silencioso) SpreadsheetApp
    .getUi()
    .alert(
      'v1.2.5 — Categorias de servicos',
      aprovados + '/' + testes.length +
        ' testes aprovados.' + detalhes,
      SpreadsheetApp.getUi().ButtonSet.OK
    );

  return {
    ok: aprovados === testes.length,
    aprovados: aprovados,
    total: testes.length,
    falhas: falhas,
    testes: testes
  };
}


function escaparRegexV127_(texto) {
  return String(texto || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function correspondeTermoCategoriaV127_(haystack, termo) {
  const base = normalizarTexto_(haystack).replace(/(\d)[.,](?=\d)/g, '$1');
  const alvo = normalizarTexto_(termo).replace(/(\d)[.,](?=\d)/g, '$1');
  if (!base || !alvo) return false;
  const regex = new RegExp('(?:^|[^a-z0-9])' + escaparRegexV127_(alvo) + '(?:$|[^a-z0-9])');
  return regex.test(base);
}

function categoriasDoTipoV127_(tipo, context) {
  const tipoNorm = normalizarTexto_(tipo);
  if (context && context.categoriesByType && tipoNorm && Array.isArray(context.categoriesByType[tipoNorm]) && context.categoriesByType[tipoNorm].length) {
    return context.categoriesByType[tipoNorm];
  }
  return (context && Array.isArray(context.categories)) ? context.categories : [];
}

function validarCategoriaPorTipoV127_(tx, context) {
  const out = Object.assign({}, tx || {});
  const permitidas = categoriasDoTipoV127_(out.tipo, context);
  if (!permitidas.length) return out;
  const desejada = normalizarTexto_(out.categoria);
  const oficial = permitidas.find(cat => normalizarTexto_(cat) === desejada);
  if (oficial) {
    out.categoria = oficial;
    return out;
  }
  out.categoria = categoriaPadraoMovimentacaoV121C_(out.tipo || 'Despesa', permitidas);
  return out;
}

function aplicarPalavrasChaveCategoriaV127_(tx, textoOriginal, context) {
  const details = (context && Array.isArray(context.categoryDetails)) ? context.categoryDetails : [];
  if (!details.length) return { ok: true, transacao: tx };
  const tipoNorm = normalizarTexto_(tx && tx.tipo);
  const elegiveis = tipoNorm ? details.filter(item => !item.tipoNormalizado || item.tipoNormalizado === tipoNorm) : details;
  const haystack = [textoOriginal || '', (tx && tx.descricao) || '', (tx && tx.favorecido) || '', (tx && tx.observacao) || ''].join(' ');
  const matches = [];
  elegiveis.forEach(item => {
    (item.palavrasChave || []).forEach(kw => {
      if (correspondeTermoCategoriaV127_(haystack, kw)) {
        matches.push({ categoria: item.nome, termo: kw, tamanho: normalizarTexto_(kw).length });
      }
    });
  });
  if (!matches.length) return { ok: true, transacao: tx };
  matches.sort((a, b) => b.tamanho - a.tamanho);
  const out = Object.assign({}, tx || {});
  out.categoria = matches[0].categoria;
  return { ok: true, transacao: out, palavraChaveAplicada: matches[0] };
}

function aplicarPoliticaCategoriaRC3F36_(
  tx,
  textoOriginal,
  context,
  assinaturasOverride
) {
  tx = complementarFavorecidoV126_(tx, textoOriginal, context);
  const categoriaExplicita = categoriaExplicitaV126_(textoOriginal, context);
  if (categoriaExplicita) {
    tx.categoria = categoriaExplicita;
    return { ok: true, transacao: validarCategoriaPorTipoV127_(tx, context) };
  }

  // 1. RegrasCategorias explicitas tem prioridade final deterministica.
  const regraResultado = aplicarRegraCategoria_(
    Object.assign({}, tx || {}),
    textoOriginal,
    context
  );
  if (!regraResultado.ok) {
    return regraResultado;
  }
  if (regraResultado.regraAplicada) {
    regraResultado.transacao = validarCategoriaPorTipoV127_(regraResultado.transacao, context);
    return regraResultado;
  }

  // 2. Assinatura ativa conhecida corrige quando nao houve regra explicita.
  const categoriaServico =
    aplicarCategoriaServicoConhecidoRC3F33_(
      regraResultado.transacao,
      textoOriginal,
      context,
      assinaturasOverride
    );

  if (!categoriaServico.ok) {
    return categoriaServico;
  }
  if (categoriaServico.assinaturaAplicada) {
    categoriaServico.transacao = validarCategoriaPorTipoV127_(categoriaServico.transacao, context);
    return categoriaServico;
  }

  // 3. Palavras-chave da aba Categorias refinam categorias ausentes ou genericas.
  const catAtualNorm = normalizarTexto_(categoriaServico.transacao && categoriaServico.transacao.categoria);
  const ehGenerica = !catAtualNorm || catAtualNorm === 'outros' || catAtualNorm === 'outras receitas' || catAtualNorm === 'outras despesas';
  let finalTx = categoriaServico.transacao;
  if (ehGenerica) {
    const kwResultado = aplicarPalavrasChaveCategoriaV127_(finalTx, textoOriginal, context);
    finalTx = kwResultado.transacao;
  }

  return {
    ok: true,
    transacao: validarCategoriaPorTipoV127_(finalTx, context)
  };
}

// ===================================================================
// RC3 F3.3 — CATEGORIA DETERMINISTICA POR SERVICO CONHECIDO
//
// Ordem de precedencia:
// 1. Gemini sugere a categoria.
// 2. Assinatura ativa conhecida pode corrigir a categoria.
// 3. RegrasCategorias explicitas continuam com prioridade final.
// ===================================================================

function aplicarCategoriaServicoConhecidoRC3F33_(
  tx,
  textoOriginal,
  context,
  assinaturasOverride
) {
  const out =
    Object.assign(
      {},
      tx || {}
    );

  const assinaturas =
    Array.isArray(
      assinaturasOverride
    )
      ? assinaturasOverride
      : lerAssinaturas_();

  const ativas =
    assinaturas
      .filter(item =>
        item &&
        item.servico &&
        item.categoria &&
        assinaturaAtiva_(
          item
        )
      );

  if (!ativas.length) {
    return {
      ok: true,
      transacao:
        out
    };
  }

  const categorias =
    context &&
    Array.isArray(
      context.categories
    )
      ? context.categories
      : [];

  const haystack =
    normalizarTexto_(
      [
        out.descricao ||
          '',
        textoOriginal ||
          ''
      ].join(
        ' '
      )
    );

  if (!haystack) {
    return {
      ok: true,
      transacao:
        out
    };
  }

  const matches =
    ativas
      .filter(item => {
        const servico =
          normalizarTexto_(
            item.servico
          );

        return (
          servico.length >=
            3 &&
          haystack.includes(
            servico
          )
        );
      })
      .sort(
        (a, b) =>
          normalizarTexto_(
            b.servico
          ).length -
          normalizarTexto_(
            a.servico
          ).length
      );

  if (!matches.length) {
    return {
      ok: true,
      transacao:
        out
    };
  }

  const tamanhoMaior =
    normalizarTexto_(
      matches[0].servico
    ).length;

  const principais =
    matches.filter(item =>
      normalizarTexto_(
        item.servico
      ).length ===
      tamanhoMaior
    );

  const categoriasPrincipais =
    Array.from(
      new Set(
        principais.map(item =>
          normalizarTexto_(
            item.categoria
          )
        )
      )
    );

  if (
    categoriasPrincipais.length >
      1
  ) {
    return {
      ok: false,
      mensagem:
        'Conflito entre servicos conhecidos para a categoria: ' +
        principais
          .map(item =>
            item.servico +
            ' → ' +
            item.categoria
          )
          .join(
            '; '
          )
    };
  }

  const assinatura =
    principais[0];

  const categoriaNorm =
    normalizarTexto_(
      assinatura.categoria
    );

  const categoriaOficial =
    categorias.find(categoria =>
      normalizarTexto_(
        categoria
      ) ===
      categoriaNorm
    );

  if (
    categorias.length &&
    !categoriaOficial
  ) {
    return {
      ok: false,
      mensagem:
        'A assinatura "' +
        assinatura.servico +
        '" esta cadastrada na categoria "' +
        assinatura.categoria +
        '", mas essa categoria nao esta ativa/cadastrada.'
    };
  }

  out.categoria =
    categoriaOficial ||
    assinatura.categoria;

  const marcador =
    'Categoria definida por servico conhecido: "' +
    assinatura.servico +
    '"';

  const observacaoAtual =
    String(
      out.observacao ||
      ''
    );

  if (
    !observacaoAtual.includes(
      marcador
    )
  ) {
    out.observacao =
      [
        observacaoAtual,
        marcador
      ]
        .filter(Boolean)
        .join(
          ' | '
        );
  }

  return {
    ok: true,
    transacao:
      out,
    assinaturaAplicada:
      assinatura
  };
}

function aplicarRegraCategoria_(tx, textoOriginal, context) {
  const rules =
    context.categoryRules || [];

  if (!rules.length) {
    return {
      ok: true,
      transacao: tx
    };
  }

  const categoriasAtivas =
    new Set(
      (context.categories || [])
        .map(categoria =>
          normalizarTexto_(categoria)
        )
    );

  const haystack =
    normalizarTexto_(
      [
        textoOriginal || '',
        tx.descricao || '',
        tx.observacao || ''
      ].join(' ')
    );

  if (!haystack) {
    return {
      ok: true,
      transacao: tx
    };
  }

  const matches =
    rules
      .filter(rule => {
        const termo =
          normalizarTexto_(
            rule.textoContem
          );

        if (!termo) {
          return false;
        }

        return correspondeTermoCategoriaV127_(
          haystack,
          termo
        );
      })
      .sort((a, b) => {
        if (
          b.prioridade !==
          a.prioridade
        ) {
          return (
            b.prioridade -
            a.prioridade
          );
        }

        return (
          normalizarTexto_(b.textoContem).length -
          normalizarTexto_(a.textoContem).length
        );
      });

  if (!matches.length) {
    return {
      ok: true,
      transacao: tx
    };
  }

  const maiorPrioridade =
    matches[0].prioridade;

  const principais =
    matches.filter(rule => {
      return (
        rule.prioridade ===
        maiorPrioridade
      );
    });

  const categoriasPrincipais =
    Array.from(
      new Set(
        principais.map(rule =>
          normalizarTexto_(
            rule.categoria
          )
        )
      )
    );

  // Se duas regras de mesma prioridade apontarem para categorias
  // diferentes, nao escolhemos silenciosamente.
  if (
    categoriasPrincipais.length > 1
  ) {
    return {
      ok: false,
      mensagem:
        'Conflito nas regras de categoria. Regras de mesma prioridade apontam para categorias diferentes: ' +
        principais
          .map(rule =>
            '"' +
            rule.textoContem +
            '" → ' +
            rule.categoria
          )
          .join('; ')
    };
  }

  const regraEscolhida =
    principais[0];

  const categoriaNormalizada =
    normalizarTexto_(
      regraEscolhida.categoria
    );

  if (
    !categoriasAtivas.has(
      categoriaNormalizada
    )
  ) {
    return {
      ok: false,
      mensagem:
        'A regra "' +
        regraEscolhida.textoContem +
        '" aponta para a categoria "' +
        regraEscolhida.categoria +
        '", mas essa categoria nao esta ativa/cadastrada.'
    };
  }

  const categoriaOficial =
    (context.categories || [])
      .find(categoria => {
        return (
          normalizarTexto_(categoria) ===
          categoriaNormalizada
        );
      }) ||
    regraEscolhida.categoria;

  tx.categoria =
    categoriaOficial;

  const observacaoRegra =
    'Categoria definida por regra: "' +
    regraEscolhida.textoContem +
    '"';

  tx.observacao =
    [
      tx.observacao || '',
      observacaoRegra
    ]
      .filter(Boolean)
      .join(' | ');

  return {
    ok: true,
    transacao: tx,
    regraAplicada: regraEscolhida
  };
}

function sincronizarAssinaturas() {
  const resultado =
    sincronizarAssinaturasRecorrencias_();

  atualizarResumoAssinaturas_();

  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    'Assinaturas sincronizadas. Novas recorrencias: ' +
      resultado.criadas +
      '. Recorrencias atualizadas: ' +
      resultado.atualizadas +
      '.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function sincronizarAssinaturasRecorrencias_() {
  const ss =
    getFinanceSpreadsheet_();

  const subSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.SUBSCRIPTIONS
    );

  if (
    !subSheet ||
    subSheet.getLastRow() < 2
  ) {
    return {
      criadas: 0,
      atualizadas: 0
    };
  }

  const recSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.RECURRENCES
    );

  configurarRecorrencias_(recSheet);

  const context =
    getFinanceContext_();

  const subRows =
    subSheet
      .getRange(
        2,
        1,
        subSheet.getLastRow() - 1,
        15
      )
      .getValues();

  let recRows = [];

  if (recSheet.getLastRow() >= 2) {
    recRows =
      recSheet
        .getRange(
          2,
          1,
          recSheet.getLastRow() - 1,
          15
        )
        .getValues();
  }

  const recById = {};

  recRows.forEach((row, index) => {
    const id =
      String(row[0] || '').trim();

    if (id) {
      recById[id] = {
        row: row,
        sheetRow: index + 2
      };
    }
  });

  let criadas = 0;
  let atualizadas = 0;

  subRows.forEach((row, index) => {
    const sheetRow =
      index + 2;

    const id =
      String(row[0] || '').trim();

    const servico =
      String(row[1] || '').trim();

    const categoria =
      String(row[3] || '').trim();

    const valor =
      Number(row[4] || 0);

    const frequencia =
      normalizarTexto_(row[5]);

    const dia =
      Number(row[6] || 0);

    const meio =
      String(row[7] || '').trim();

    let cartao =
      String(row[8] || '').trim();

    const status =
      normalizarTexto_(row[9]);

    const inicio =
      row[10] instanceof Date
        ? row[10]
        : new Date();

    let recorrenciaId =
      String(row[12] || '').trim();

    const observacao =
      String(row[13] || '').trim();

    const ativa =
      status === 'ativa' ||
      status === 'sim';

    const proxima =
      ativa
        ? calcularProximaCobrancaAssinatura_(
            inicio,
            dia,
            frequencia
          )
        : null;

    subSheet
      .getRange(
        sheetRow,
        12
      )
      .setValue(
        proxima || ''
      )
      .setNumberFormat(
        'dd/MM/yyyy'
      );

    if (
      !servico ||
      !Number.isFinite(valor) ||
      valor <= 0 ||
      !Number.isInteger(dia) ||
      dia < 1 ||
      dia > 31
    ) {
      return;
    }

    // A engine atual de recorrencias suporta apenas mensal.
    if (frequencia !== 'mensal') {
      return;
    }

    // Usa o nome oficial do cartao, quando houver correspondencia.
    if (
      normalizarTexto_(meio) === 'credito' &&
      cartao
    ) {
      const matches =
        (context.cards || [])
          .filter(card => {
            const ref =
              normalizarTexto_(cartao);

            return (
              normalizarTexto_(card.nome) === ref ||
              normalizarTexto_(card.instituicao) === ref
            );
          });

      if (matches.length === 1) {
        cartao =
          matches[0].nome;
      }
    }

    let linked =
      recorrenciaId
        ? recById[recorrenciaId]
        : null;

    // Evita duplicar recorrencias que ja tenham sido cadastradas manualmente.
    if (!linked) {
      const candidato =
        recRows
          .map((recRow, recIndex) => ({
            row: recRow,
            sheetRow: recIndex + 2
          }))
          .find(item => {
            const recDescricao =
              normalizarTexto_(
                item.row[1]
              );

            const recValor =
              Number(item.row[4] || 0);

            const recMeio =
              normalizarTexto_(
                item.row[6]
              );

            const recCartao =
              normalizarTexto_(
                item.row[7]
              );

            const recDia =
              Number(item.row[8] || 0);

            return (
              recDescricao ===
                normalizarTexto_(servico) &&
              Math.abs(recValor - valor) <= 0.01 &&
              recMeio === normalizarTexto_(meio) &&
              recCartao === normalizarTexto_(cartao) &&
              recDia === dia
            );
          });

      if (candidato) {
        recorrenciaId =
          String(
            candidato.row[0] || ''
          );

        linked =
          candidato;

        subSheet
          .getRange(
            sheetRow,
            13
          )
          .setValue(
            recorrenciaId
          );
      }
    }

    if (linked) {
      const ultimaGeracao =
        linked.row[12] instanceof Date
          ? linked.row[12]
          : '';

      const criadoEm =
        linked.row[14] instanceof Date
          ? linked.row[14]
          : new Date();

      const contaAtual =
        String(
          linked.row[5] || ''
        ).trim();

      const conta =
        contaAtual &&
        normalizarTexto_(contaAtual) !==
          'nao informado'
          ? contaAtual
          : obterContaVinculadaCartao_(
              cartao,
              context.cards || []
            );

      const updated = [
        recorrenciaId,
        servico,
        'Despesa',
        categoria || 'Assinaturas',
        valor,
        conta || 'Nao informado',
        meio || 'Credito',
        cartao,
        dia,
        inicio,
        '',
        ativa ? 'Sim' : 'Nao',
        ultimaGeracao,
        'Assinatura vinculada: ' + servico,
        criadoEm
      ];

      recSheet
        .getRange(
          linked.sheetRow,
          1,
          1,
          15
        )
        .setValues([updated]);

      atualizadas += 1;
      return;
    }

    // Assinatura inativa sem recorrencia existente nao cria uma nova.
    if (!ativa) {
      return;
    }

    recorrenciaId =
      Utilities.getUuid();

    const conta =
      obterContaVinculadaCartao_(
        cartao,
        context.cards || []
      );

    const newRecurrence = [
      recorrenciaId,
      servico,
      'Despesa',
      categoria || 'Assinaturas',
      valor,
      conta || 'Nao informado',
      meio || 'Credito',
      cartao,
      dia,
      inicio,
      '',
      'Sim',
      '',
      'Assinatura vinculada: ' + servico,
      new Date()
    ];

    recSheet.appendRow(
      newRecurrence
    );

    const newSheetRow =
      recSheet.getLastRow();

    recSheet
      .getRange(
        newSheetRow,
        5
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );

    recSheet
      .getRange(
        newSheetRow,
        10,
        1,
        2
      )
      .setNumberFormat(
        'dd/MM/yyyy'
      );

    recSheet
      .getRange(
        newSheetRow,
        13
      )
      .setNumberFormat(
        'dd/MM/yyyy'
      );

    recSheet
      .getRange(
        newSheetRow,
        15
      )
      .setNumberFormat(
        'dd/MM/yyyy HH:mm'
      );

    subSheet
      .getRange(
        sheetRow,
        13
      )
      .setValue(
        recorrenciaId
      );

    const recRecord = {
      row: newRecurrence,
      sheetRow: newSheetRow
    };

    recRows.push(
      newRecurrence
    );

    recById[recorrenciaId] =
      recRecord;

    criadas += 1;
  });

  return {
    criadas: criadas,
    atualizadas: atualizadas
  };
}

function obterContaVinculadaCartao_(cartao, cards) {
  const ref =
    normalizarTexto_(cartao);

  if (!ref) {
    return '';
  }

  const matches =
    cards.filter(card => {
      return (
        normalizarTexto_(card.nome) === ref ||
        normalizarTexto_(card.instituicao) === ref
      );
    });

  if (matches.length === 1) {
    return (
      matches[0].contaVinculada ||
      ''
    );
  }

  return '';
}

function calcularProximaCobrancaAssinatura_(
  inicio,
  dia,
  frequencia
) {
  const hoje =
    new Date();

  const referencia =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      hoje.getDate(),
      12,
      0,
      0
    );

  if (
    normalizarTexto_(frequencia) !==
    'mensal'
  ) {
    return null;
  }

  let candidata =
    dataComDiaSeguro_(
      referencia.getFullYear(),
      referencia.getMonth(),
      dia
    );

  if (
    candidata.getTime() <
    referencia.getTime()
  ) {
    candidata =
      dataComDiaSeguro_(
        referencia.getFullYear(),
        referencia.getMonth() + 1,
        dia
      );
  }

  if (
    inicio instanceof Date
  ) {
    const inicioLocal =
      new Date(
        inicio.getFullYear(),
        inicio.getMonth(),
        inicio.getDate(),
        12,
        0,
        0,
        0
      );

    if (
      candidata.getTime() <
      inicioLocal.getTime()
    ) {
      candidata =
        calcularPrimeiraOcorrenciaMensal_(
          inicioLocal,
          dia
        );
    }
  }

  return candidata;
}

function atualizarResumoAssinaturas_() {
  const ss =
    getFinanceSpreadsheet_();

  const subSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.SUBSCRIPTIONS
    );

  const summarySheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.SUBSCRIPTION_SUMMARY
    );

  configurarResumoAssinaturas_(
    summarySheet
  );

  if (
    !subSheet ||
    subSheet.getLastRow() < 2
  ) {
    return;
  }

  const values =
    subSheet
      .getRange(
        2,
        1,
        subSheet.getLastRow() - 1,
        15
      )
      .getValues();

  const ativas = [];

  values.forEach(row => {
    const servico =
      String(row[1] || '').trim();

    const categoria =
      String(row[3] || '').trim();

    const valor =
      Number(row[4] || 0);

    const frequencia =
      normalizarTexto_(row[5]);

    const status =
      normalizarTexto_(row[9]);

    const proxima =
      row[11] instanceof Date
        ? row[11]
        : null;

    const ativa =
      status === 'ativa' ||
      status === 'sim';

    if (
      !ativa ||
      !servico ||
      !Number.isFinite(valor) ||
      valor <= 0
    ) {
      return;
    }

    let mensal = 0;
    let anual = 0;

    if (frequencia === 'mensal') {
      mensal =
        valor;

      anual =
        valor * 12;
    } else if (frequencia === 'anual') {
      mensal =
        valor / 12;

      anual =
        valor;
    } else {
      return;
    }

    ativas.push({
      servico: servico,
      categoria: categoria,
      valor: valor,
      frequencia:
        frequencia === 'mensal'
          ? 'Mensal'
          : 'Anual',
      mensal:
        Math.round(
          mensal * 100
        ) / 100,
      anual:
        Math.round(
          anual * 100
        ) / 100,
      proxima: proxima
    });
  });

  const custoMensal =
    Math.round(
      ativas.reduce(
        (sum, item) =>
          sum + item.mensal,
        0
      ) * 100
    ) / 100;

  const custoAnual =
    Math.round(
      ativas.reduce(
        (sum, item) =>
          sum + item.anual,
        0
      ) * 100
    ) / 100;

  const hoje =
    new Date();

  const inicioHoje =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      hoje.getDate(),
      0,
      0,
      0
    );

  const limite7Dias =
    new Date(
      inicioHoje.getFullYear(),
      inicioHoje.getMonth(),
      inicioHoje.getDate() + 7,
      23,
      59,
      59
    );

  const proximos7 =
    Math.round(
      ativas.reduce(
        (sum, item) => {
          if (
            item.proxima &&
            item.proxima.getTime() >=
              inicioHoje.getTime() &&
            item.proxima.getTime() <=
              limite7Dias.getTime()
          ) {
            return (
              sum + item.valor
            );
          }

          return sum;
        },
        0
      ) * 100
    ) / 100;

  const proximaAssinatura =
    ativas
      .filter(item =>
        item.proxima instanceof Date
      )
      .sort((a, b) => {
        return (
          a.proxima.getTime() -
          b.proxima.getTime()
        );
      })[0] || null;

  summarySheet
    .getRange('B4')
    .setValue(
      ativas.length
    );

  summarySheet
    .getRange('B5')
    .setValue(
      custoMensal
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  summarySheet
    .getRange('B6')
    .setValue(
      custoAnual
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  summarySheet
    .getRange('B7')
    .setValue(
      proximos7
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  if (proximaAssinatura) {
    summarySheet
      .getRange('E4')
      .setValue(
        proximaAssinatura.servico +
        ' · R$ ' +
        proximaAssinatura.valor
          .toFixed(2)
          .replace('.', ',')
      );

    summarySheet
      .getRange('E5')
      .setValue(
        proximaAssinatura.proxima
      )
      .setNumberFormat(
        'dd/MM/yyyy'
      );
  }

  const rows =
    ativas
      .sort((a, b) => {
        if (
          a.proxima &&
          b.proxima
        ) {
          return (
            a.proxima.getTime() -
            b.proxima.getTime()
          );
        }

        return a.servico.localeCompare(
          b.servico
        );
      })
      .map(item => [
        item.servico,
        item.categoria,
        item.valor,
        item.frequencia,
        item.mensal,
        item.anual,
        item.proxima || ''
      ]);

  if (rows.length) {
    summarySheet
      .getRange(
        11,
        1,
        rows.length,
        7
      )
      .setValues(rows);

    summarySheet
      .getRange(
        11,
        3,
        rows.length,
        1
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );

    summarySheet
      .getRange(
        11,
        5,
        rows.length,
        2
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );

    summarySheet
      .getRange(
        11,
        7,
        rows.length,
        1
      )
      .setNumberFormat(
        'dd/MM/yyyy'
      );
  }
}

function listarAssinaturasParaContexto_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.SUBSCRIPTIONS
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return 'nenhuma';
  }

  const values =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        15
      )
      .getValues();

  return values
    .filter(row =>
      String(row[1] || '').trim()
    )
    .map(row => {
      return [
        'servico=' +
          String(row[1] || ''),
        'plano=' +
          String(row[2] || ''),
        'valor=' +
          Number(row[4] || 0),
        'frequencia=' +
          String(row[5] || ''),
        'dia=' +
          Number(row[6] || 0),
        'cartao=' +
          String(row[8] || ''),
        'status=' +
          String(row[9] || '')
      ].join('|');
    })
    .join('; ');
}

function lerAssinaturas_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.SUBSCRIPTIONS
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return [];
  }

  return sheet
    .getRange(
      2,
      1,
      sheet.getLastRow() - 1,
      15
    )
    .getValues()
    .map((row, index) => {
      const frequencia =
        normalizarTexto_(row[5]);

      const valor =
        Number(row[4] || 0);

      let mensal = 0;
      let anual = 0;

      if (frequencia === 'mensal') {
        mensal = valor;
        anual = valor * 12;
      } else if (frequencia === 'anual') {
        mensal = valor / 12;
        anual = valor;
      }

      return {
        sheetRow: index + 2,
        id: String(row[0] || '').trim(),
        servico: String(row[1] || '').trim(),
        plano: String(row[2] || '').trim(),
        categoria: String(row[3] || '').trim(),
        valor: valor,
        frequencia: String(row[5] || '').trim(),
        dia: Number(row[6] || 0),
        meioPagamento: String(row[7] || '').trim(),
        cartao: String(row[8] || '').trim(),
        status: String(row[9] || '').trim(),
        inicio:
          row[10] instanceof Date
            ? row[10]
            : null,
        proxima:
          row[11] instanceof Date
            ? row[11]
            : null,
        recorrenciaId:
          String(row[12] || '').trim(),
        observacao:
          String(row[13] || '').trim(),
        mensal:
          Math.round(mensal * 100) / 100,
        anual:
          Math.round(anual * 100) / 100
      };
    })
    .filter(item =>
      item.servico
    );
}

function assinaturaAtiva_(item) {
  const status =
    normalizarTexto_(
      item.status
    );

  return (
    status === 'ativa' ||
    status === 'sim'
  );
}

function localizarAssinatura_(referencia) {
  const ref =
    normalizarTexto_(
      referencia
    );

  if (!ref) {
    return {
      ok: false,
      mensagem: 'Qual assinatura voce quer alterar?'
    };
  }

  const assinaturas =
    lerAssinaturas_();

  const exatas =
    assinaturas.filter(item => {
      return (
        normalizarTexto_(
          item.servico
        ) === ref
      );
    });

  if (exatas.length === 1) {
    return {
      ok: true,
      assinatura: exatas[0]
    };
  }

  const parciais =
    assinaturas.filter(item => {
      const nome =
        normalizarTexto_(
          item.servico
        );

      return (
        nome.includes(ref) ||
        ref.includes(nome)
      );
    });

  if (parciais.length === 1) {
    return {
      ok: true,
      assinatura: parciais[0]
    };
  }

  if (parciais.length > 1) {
    return {
      ok: false,
      mensagem:
        'A referencia "' +
        referencia +
        '" corresponde a mais de uma assinatura: ' +
        parciais
          .map(item =>
            item.servico
          )
          .join(', ') +
        '. Informe o nome exato.'
    };
  }

  return {
    ok: false,
    mensagem:
      'Nao encontrei a assinatura "' +
      referencia +
      '".'
  };
}

function separarServicosAssinatura_(texto) {
  return String(texto || '')
    .split(
      /\s*(?:,|;|\||\+|\be\b)\s*/i
    )
    .map(item =>
      item.trim()
    )
    .filter(Boolean);
}



// ===================================================================
// FINANCE AI LITE v1.2.1-dev
// FIX: interpretacao deterministica de dia/meio de pagamento
// para assinaturas quando o Gemini omite campos estruturados.
// ===================================================================

function extrairDiaCobrancaAssinaturaV121_(
  texto
) {
  const normalizado =
    normalizarTexto_(
      texto
    );

  if (!normalizado) {
    return null;
  }

  const patterns = [
    /\b(?:todo\s+dia|cada\s+dia)\s+(3[01]|[12]\d|0?[1-9])\b/,
    /\b(?:cobrado|cobrada|cobranca|cobra|cobrar|vencimento|vence)\b.{0,40}\bdia\s+(3[01]|[12]\d|0?[1-9])\b/,
    /\bmensal(?:mente)?\b.{0,40}\bdia\s+(3[01]|[12]\d|0?[1-9])\b/,
    /\bdia\s+(3[01]|[12]\d|0?[1-9])\b/
  ];

  for (
    let i = 0;
    i < patterns.length;
    i += 1
  ) {
    const match =
      normalizado.match(
        patterns[i]
      );

    if (!match) {
      continue;
    }

    const dia =
      Number(
        match[1]
      );

    if (
      Number.isInteger(
        dia
      ) &&
      dia >= 1 &&
      dia <= 31
    ) {
      return dia;
    }
  }

  return null;
}

function normalizarCamposAssinaturaV121_(
  tx,
  textoOriginal
) {
  const out =
    Object.assign(
      {},
      tx || {}
    );

  if (
    out.operacao !==
      'CriarAssinatura'
  ) {
    return out;
  }

  const diaAtual =
    Number(
      out.diaAssinatura ||
      out.diaRecorrencia ||
      0
    );

  if (
    !Number.isInteger(
      diaAtual
    ) ||
    diaAtual < 1 ||
    diaAtual > 31
  ) {
    const diaTexto =
      extrairDiaCobrancaAssinaturaV121_(
        textoOriginal
      );

    if (
      diaTexto !==
        null
    ) {
      out.diaAssinatura =
        diaTexto;
    }
  }

  const meio =
    normalizarTexto_(
      out.meioPagamento
    );

  const texto =
    normalizarTexto_(
      textoOriginal
    );

  if (
    (
      !meio ||
      meio ===
        'nao informado'
    ) &&
    /\bcredito\b/.test(
      texto
    )
  ) {
    out.meioPagamento =
      'Credito';
  }

  return out;
}

function resolverCartaoAssinaturaV121_(
  cartaoInformado,
  cards
) {
  const lista =
    Array.isArray(
      cards
    )
      ? cards
      : [];

  if (!lista.length) {
    return {
      ok: false,
      mensagem:
        'Nenhum cartao ativo esta cadastrado para a assinatura.'
    };
  }

  const informado =
    normalizarTexto_(
      cartaoInformado
    );

  const vazio =
    !informado ||
    informado ===
      'nao informado';

  if (vazio) {
    if (
      lista.length ===
        1
    ) {
      return {
        ok: true,
        cartao:
          lista[0]
      };
    }

    return {
      ok: false,
      mensagem:
        'Qual cartao sera usado para a assinatura? Cartoes ativos: ' +
        lista
          .map(
            card =>
              card.nome
          )
          .join(', ')
    };
  }

  return resolverCartao_(
    cartaoInformado,
    lista
  );
}

function processarCriacaoAssinatura_(
  tx,
  textoOriginal
) {
  const servico =
    String(
      tx.servicoAssinatura ||
      tx.descricao ||
      ''
    ).trim();

  const valor =
    Number(
      tx.valorAssinatura ||
      tx.valor ||
      0
    );

  const dia =
    Number(
      tx.diaAssinatura ||
      tx.diaRecorrencia ||
      0
    );

  const plano =
    String(
      tx.planoAssinatura || ''
    ).trim();

  let meio =
    String(
      tx.meioPagamento ||
      'Nao informado'
    ).trim();

  let cartao =
    String(
      tx.cartao || ''
    ).trim();

  if (!servico) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Qual servico deseja cadastrar como assinatura?'
    };
  }

  if (
    !Number.isFinite(valor) ||
    valor <= 0
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Qual e o valor mensal da assinatura ' +
        servico +
        '?'
    };
  }

  if (
    !Number.isInteger(dia) ||
    dia < 1 ||
    dia > 31
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Em qual dia do mes a assinatura ' +
        servico +
        ' e cobrada?'
    };
  }

  const existentes =
    lerAssinaturas_();

  const mesma =
    existentes.find(item =>
      normalizarTexto_(
        item.servico
      ) ===
      normalizarTexto_(
        servico
      )
    );

  if (mesma) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'A assinatura ' +
        mesma.servico +
        ' ja esta cadastrada com status ' +
        mesma.status +
        '. Use um comando de alterar, pausar, cancelar ou reativar em vez de criar outra.'
    };
  }

  const context =
    getFinanceContext_();

  if (
    cartao &&
    (
      normalizarTexto_(meio) ===
        'nao informado' ||
      !meio
    )
  ) {
    meio =
      'Credito';
  }

  if (
    normalizarTexto_(meio) ===
    'credito'
  ) {
    const cardResolution =
      resolverCartaoAssinaturaV121_(
        cartao,
        context.cards || []
      );

    if (!cardResolution.ok) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem:
          cardResolution.mensagem
      };
    }

    cartao =
      cardResolution.cartao.nome;

    meio =
      'Credito';
  }

  const inicio =
    parseDataOpcional_(
      tx.dataInicioRecorrencia
    ) ||
    parseDataOpcional_(
      tx.data
    ) ||
    new Date();

  const proxima =
    calcularProximaCobrancaAssinatura_(
      inicio,
      dia,
      'Mensal'
    );

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.SUBSCRIPTIONS
    );

  configurarAssinaturas_(
    sheet
  );

  const id =
    Utilities.getUuid();

  sheet.appendRow([
    id,
    servico,
    plano,
    'Assinaturas',
    arredondarDinheiro_(valor),
    'Mensal',
    dia,
    meio || 'Nao informado',
    cartao,
    'Ativa',
    inicio,
    proxima || '',
    '',
    String(
      tx.observacao ||
      textoOriginal ||
      ''
    ).trim(),
    new Date()
  ]);

  const row =
    sheet.getLastRow();

  sheet
    .getRange(
      row,
      5
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      row,
      11,
      1,
      2
    )
    .setNumberFormat(
      'dd/MM/yyyy'
    );

  sheet
    .getRange(
      row,
      15
    )
    .setNumberFormat(
      'dd/MM/yyyy HH:mm'
    );

  sincronizarAssinaturasRecorrencias_();
  atualizarResumoFinanceiro_();

  return {
    ok: true,
    mensagem:
      'Assinatura cadastrada · ' +
      servico +
      ' · ' +
      formatarBRL_(valor) +
      '/mes · dia ' +
      dia +
      (
        cartao
          ? ' · ' + cartao
          : ''
      )
  };
}


function formatarListaAssinaturasAtivasV124_(
  assinaturas,
  custoMensal
) {
  const ordenadas =
    (
      Array.isArray(
        assinaturas
      )
        ? assinaturas
        : []
    )
      .slice()
      .sort((a, b) =>
        String(
          a &&
          a.servico ||
          ''
        ).localeCompare(
          String(
            b &&
            b.servico ||
            ''
          )
        )
      );

  const linhas =
    ordenadas
      .map(item =>
        '• ' +
        item.servico +
        ' — ' +
        formatarBRL_(
          item.valor
        ) +
        '/' +
        String(
          item.frequencia ||
          ''
        ).toLowerCase()
      );

  return (
    'Assinaturas ativas (' +
    ordenadas.length +
    '):\n' +
    linhas.join(
      '\n'
    ) +
    '\n\nTotal mensal equivalente: ' +
    formatarBRL_(
      custoMensal
    ) +
    '.'
  );
}

function processarConsultaAssinaturas_(tx) {
  sincronizarAssinaturasRecorrencias_();

  const assinaturas =
    lerAssinaturas_()
      .filter(
        assinaturaAtiva_
      );

  if (!assinaturas.length) {
    return {
      ok: true,
      mensagem: 'Nao ha assinaturas ativas cadastradas.'
    };
  }

  const consulta =
    tx.consultaAssinatura;

  const custoMensal =
    Math.round(
      assinaturas.reduce(
        (sum, item) =>
          sum + item.mensal,
        0
      ) * 100
    ) / 100;

  const custoAnual =
    Math.round(
      assinaturas.reduce(
        (sum, item) =>
          sum + item.anual,
        0
      ) * 100
    ) / 100;

  if (consulta === 'Resumo') {
    return {
      ok: true,
      mensagem:
        'Assinaturas ativas: ' +
        assinaturas.length +
        ' · Custo mensal equivalente: ' +
        formatarBRL_(custoMensal) +
        ' · Custo anual projetado: ' +
        formatarBRL_(custoAnual) +
        '.'
    };
  }

  if (consulta === 'ListarAtivas') {
    return {
      ok: true,
      mensagem:
        formatarListaAssinaturasAtivasV124_(
          assinaturas,
          custoMensal
        )
    };
  }

  if (consulta === 'MaisCara') {
    const maisCara =
      assinaturas
        .slice()
        .sort((a, b) =>
          b.mensal - a.mensal
        )[0];

    return {
      ok: true,
      mensagem:
        'A assinatura de maior custo mensal equivalente e ' +
        maisCara.servico +
        ': ' +
        formatarBRL_(
          maisCara.mensal
        ) +
        ' por mes.'
    };
  }

  if (consulta === 'ProximaCobranca') {
    const comData =
      assinaturas
        .filter(item =>
          item.proxima instanceof Date
        )
        .sort((a, b) =>
          a.proxima.getTime() -
          b.proxima.getTime()
        );

    if (!comData.length) {
      return {
        ok: true,
        mensagem: 'Nao encontrei proxima cobranca calculada.'
      };
    }

    const item =
      comData[0];

    return {
      ok: true,
      mensagem:
        'A proxima cobranca e ' +
        item.servico +
        ' em ' +
        formatarDataBR_(item.proxima) +
        ', no valor de ' +
        formatarBRL_(item.valor) +
        '.'
    };
  }

  if (consulta === 'Proximos7Dias') {
    const agora =
      new Date();

    const inicio =
      new Date(
        agora.getFullYear(),
        agora.getMonth(),
        agora.getDate(),
        0,
        0,
        0
      );

    const fim =
      new Date(
        inicio.getFullYear(),
        inicio.getMonth(),
        inicio.getDate() + 7,
        23,
        59,
        59
      );

    const proximas =
      assinaturas
        .filter(item => {
          return (
            item.proxima instanceof Date &&
            item.proxima.getTime() >=
              inicio.getTime() &&
            item.proxima.getTime() <=
              fim.getTime()
          );
        })
        .sort((a, b) =>
          a.proxima.getTime() -
          b.proxima.getTime()
        );

    if (!proximas.length) {
      return {
        ok: true,
        mensagem: 'Nao ha cobrancas de assinaturas nos proximos 7 dias.'
      };
    }

    const total =
      Math.round(
        proximas.reduce(
          (sum, item) =>
            sum + item.valor,
          0
        ) * 100
      ) / 100;

    const lista =
      proximas
        .map(item =>
          formatarDataBR_(
            item.proxima
          ) +
          ' ' +
          item.servico +
          ' ' +
          formatarBRL_(
            item.valor
          )
        )
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Proximos 7 dias: ' +
        lista +
        '. Total: ' +
        formatarBRL_(total) +
        '.'
    };
  }

  if (consulta === 'EconomiaCancelamento') {
    const referencias =
      separarServicosAssinatura_(
        tx.servicosAssinatura ||
        tx.servicoAssinatura
      );

    if (!referencias.length) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem: 'Quais assinaturas voce quer simular o cancelamento?'
      };
    }

    const selecionadas = [];
    const erros = [];

    referencias.forEach(ref => {
      const result =
        localizarAssinatura_(
          ref
        );

      if (!result.ok) {
        erros.push(
          result.mensagem
        );
        return;
      }

      if (
        !assinaturaAtiva_(
          result.assinatura
        )
      ) {
        erros.push(
          result.assinatura.servico +
          ' nao esta ativa.'
        );
        return;
      }

      if (
        !selecionadas.some(item =>
          item.id ===
          result.assinatura.id
        )
      ) {
        selecionadas.push(
          result.assinatura
        );
      }
    });

    if (erros.length) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem:
          erros.join(' ')
      };
    }

    const mensal =
      Math.round(
        selecionadas.reduce(
          (sum, item) =>
            sum + item.mensal,
          0
        ) * 100
      ) / 100;

    const anual =
      Math.round(
        selecionadas.reduce(
          (sum, item) =>
            sum + item.anual,
          0
        ) * 100
      ) / 100;

    return {
      ok: true,
      mensagem:
        'Se cancelar ' +
        selecionadas
          .map(item =>
            item.servico
          )
          .join(' + ') +
        ', a economia sera de aproximadamente ' +
        formatarBRL_(mensal) +
        ' por mes e ' +
        formatarBRL_(anual) +
        ' por ano. Nenhuma assinatura foi alterada.'
    };
  }

  return {
    ok: false,
    mensagem: 'Consulta de assinaturas nao reconhecida.'
  };
}

function prepararAlteracaoAssinatura_(tx) {
  const result =
    localizarAssinatura_(
      tx.servicoAssinatura
    );

  if (!result.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: result.mensagem
    };
  }

  const assinatura =
    result.assinatura;

  const novoValor =
    Number(
      tx.novoValorAssinatura || 0
    );

  const novoDia =
    Number(
      tx.novoDiaAssinatura || 0
    );

  const novoPlano =
    String(
      tx.novoPlanoAssinatura || ''
    ).trim();

  const updates = {};
  const mudancas = [];

  if (
    Number.isFinite(novoValor) &&
    novoValor > 0 &&
    Math.abs(
      novoValor -
      assinatura.valor
    ) > 0.001
  ) {
    updates.valor =
      novoValor;

    mudancas.push(
      'valor ' +
      formatarBRL_(
        assinatura.valor
      ) +
      ' → ' +
      formatarBRL_(
        novoValor
      )
    );
  }

  if (
    Number.isInteger(novoDia) &&
    novoDia >= 1 &&
    novoDia <= 31 &&
    novoDia !==
      assinatura.dia
  ) {
    updates.dia =
      novoDia;

    mudancas.push(
      'dia ' +
      assinatura.dia +
      ' → ' +
      novoDia
    );
  }

  if (
    novoPlano &&
    normalizarTexto_(
      novoPlano
    ) !==
      normalizarTexto_(
        assinatura.plano
      )
  ) {
    updates.plano =
      novoPlano;

    mudancas.push(
      'plano "' +
      (assinatura.plano || 'nao informado') +
      '" → "' +
      novoPlano +
      '"'
    );
  }

  if (!mudancas.length) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Nao identifiquei nenhuma alteracao nova para ' +
        assinatura.servico +
        '.'
    };
  }

  salvarAcaoAssinaturaPendente_({
    tipo: 'AlterarAssinatura',
    assinaturaId:
      assinatura.id,
    servico:
      assinatura.servico,
    updates: updates,
    criadoEm:
      Date.now()
  });

  return {
    ok: false,
    precisaConfirmacao: true,
    mensagem:
      'Confirma a alteracao de ' +
      assinatura.servico +
      ': ' +
      mudancas.join('; ') +
      '? Digite CONFIRMAR para aplicar ou CANCELAR para desistir.'
  };
}

function prepararStatusAssinatura_(tx) {
  const result =
    localizarAssinatura_(
      tx.servicoAssinatura
    );

  if (!result.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: result.mensagem
    };
  }

  const assinatura =
    result.assinatura;

  const status =
    String(
      tx.statusAssinatura || ''
    ).trim();

  const allowed = [
    'Ativa',
    'Pausada',
    'Cancelada'
  ];

  if (!allowed.includes(status)) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Informe se deseja ativar, pausar ou cancelar a assinatura.'
    };
  }

  if (
    normalizarTexto_(status) ===
    normalizarTexto_(
      assinatura.status
    )
  ) {
    return {
      ok: true,
      mensagem:
        assinatura.servico +
        ' ja esta com status ' +
        status +
        '.'
    };
  }

  salvarAcaoAssinaturaPendente_({
    tipo: 'StatusAssinatura',
    assinaturaId:
      assinatura.id,
    servico:
      assinatura.servico,
    status: status,
    criadoEm:
      Date.now()
  });

  const verbo =
    status === 'Cancelada'
      ? 'cancelar'
      : status === 'Pausada'
        ? 'pausar'
        : 'reativar';

  return {
    ok: false,
    precisaConfirmacao: true,
    mensagem:
      'Confirma ' +
      verbo +
      ' a assinatura ' +
      assinatura.servico +
      '? Digite CONFIRMAR para aplicar ou CANCELAR para desistir.'
  };
}

function salvarAcaoAssinaturaPendente_(acao) {
  // Mantem apenas uma mutacao sensivel pendente por usuario.
  limparEdicaoTransacaoPendente_();
  limparExclusaoTransacaoPendente_();
  limparDesfazerOperacaoPendente_();

  PropertiesService
    .getUserProperties()
    .setProperty(
      'FINANCE_AI_PENDING_SUBSCRIPTION_ACTION',
      JSON.stringify(acao)
    );
}

function obterAcaoAssinaturaPendente_() {
  const props =
    PropertiesService
      .getUserProperties();

  const raw =
    props.getProperty(
      'FINANCE_AI_PENDING_SUBSCRIPTION_ACTION'
    );

  if (!raw) {
    return null;
  }

  try {
    const acao =
      JSON.parse(raw);

    const idade =
      Date.now() -
      Number(
        acao.criadoEm || 0
      );

    // Confirmacoes expiram em 15 minutos.
    if (
      !Number.isFinite(idade) ||
      idade >
        15 * 60 * 1000
    ) {
      props.deleteProperty(
        'FINANCE_AI_PENDING_SUBSCRIPTION_ACTION'
      );

      return null;
    }

    return acao;
  } catch (e) {
    props.deleteProperty(
      'FINANCE_AI_PENDING_SUBSCRIPTION_ACTION'
    );

    return null;
  }
}

function limparAcaoAssinaturaPendente_() {
  PropertiesService
    .getUserProperties()
    .deleteProperty(
      'FINANCE_AI_PENDING_SUBSCRIPTION_ACTION'
    );
}

function executarAcaoAssinaturaPendente_(acao) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.SUBSCRIPTIONS
    );

  if (!sheet) {
    limparAcaoAssinaturaPendente_();

    return {
      ok: false,
      mensagem: 'A aba Assinaturas nao existe.'
    };
  }

  const assinaturas =
    lerAssinaturas_();

  const assinatura =
    assinaturas.find(item =>
      item.id ===
      acao.assinaturaId
    );

  if (!assinatura) {
    limparAcaoAssinaturaPendente_();

    return {
      ok: false,
      mensagem: 'A assinatura da confirmacao nao foi encontrada.'
    };
  }

  let mensagem = '';

  if (
    acao.tipo ===
    'AlterarAssinatura'
  ) {
    const updates =
      acao.updates || {};

    if (
      Number.isFinite(
        Number(updates.valor)
      ) &&
      Number(updates.valor) > 0
    ) {
      sheet
        .getRange(
          assinatura.sheetRow,
          5
        )
        .setValue(
          Number(updates.valor)
        )
        .setNumberFormat(
          'R$ #,##0.00'
        );
    }

    if (
      Number.isInteger(
        Number(updates.dia)
      ) &&
      Number(updates.dia) >= 1 &&
      Number(updates.dia) <= 31
    ) {
      sheet
        .getRange(
          assinatura.sheetRow,
          7
        )
        .setValue(
          Number(updates.dia)
        );
    }

    if (
      typeof updates.plano ===
        'string' &&
      updates.plano.trim()
    ) {
      sheet
        .getRange(
          assinatura.sheetRow,
          3
        )
        .setValue(
          updates.plano.trim()
        );
    }

    mensagem =
      assinatura.servico +
      ' atualizado com sucesso.';
  } else if (
    acao.tipo ===
    'StatusAssinatura'
  ) {
    const status =
      String(
        acao.status || ''
      );

    sheet
      .getRange(
        assinatura.sheetRow,
        10
      )
      .setValue(
        status
      );

    mensagem =
      assinatura.servico +
      ' agora esta ' +
      status.toLowerCase() +
      '.';
  } else {
    limparAcaoAssinaturaPendente_();

    return {
      ok: false,
      mensagem: 'Tipo de alteracao pendente invalido.'
    };
  }

  limparAcaoAssinaturaPendente_();

  sincronizarAssinaturasRecorrencias_();
  atualizarResumoFinanceiro_();

  return {
    ok: true,
    mensagem: mensagem
  };
}

function formatarBRL_(valor) {
  return (
    'R$ ' +
    Number(valor || 0)
      .toFixed(2)
      .replace('.', ',')
  );
}

function formatarDataBR_(data) {
  if (!(data instanceof Date)) {
    return '';
  }

  return Utilities.formatDate(
    data,
    FINANCE_AI.TIMEZONE,
    'dd/MM/yyyy'
  );
}

function listarMetasParaContexto_() {
  const metas =
    lerMetas_();

  if (!metas.length) {
    return 'nenhuma';
  }

  return metas
    .map(meta => [
      'nome=' + meta.nome,
      'alvo=' + meta.valorAlvo,
      'acumulado=' + meta.acumulado,
      'status=' + meta.status,
      'dataAlvo=' +
        (
          meta.dataAlvo
            ? Utilities.formatDate(
                meta.dataAlvo,
                FINANCE_AI.TIMEZONE,
                'yyyy-MM-dd'
              )
            : ''
        )
    ].join('|'))
    .join('; ');
}

function lerMetas_() {
  const ss =
    getFinanceSpreadsheet_();

  const goalsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.GOALS
    );

  if (
    !goalsSheet ||
    goalsSheet.getLastRow() < 2
  ) {
    return [];
  }

  const contributionSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.GOAL_CONTRIBUTIONS
    );

  const aportesPorMeta = {};

  if (
    contributionSheet &&
    contributionSheet.getLastRow() >= 2
  ) {
    const values =
      contributionSheet
        .getRange(
          2,
          1,
          contributionSheet.getLastRow() - 1,
          9
        )
        .getValues();

    values.forEach(row => {
      const metaId =
        String(row[2] || '').trim();

      const valor =
        Number(row[4] || 0);

      if (
        metaId &&
        Number.isFinite(valor) &&
        valor > 0
      ) {
        aportesPorMeta[metaId] =
          (aportesPorMeta[metaId] || 0) +
          valor;
      }
    });
  }

  return goalsSheet
    .getRange(
      2,
      1,
      goalsSheet.getLastRow() - 1,
      10
    )
    .getValues()
    .map((row, index) => {
      const id =
        String(row[0] || '').trim();

      const valorInicial =
        Number(row[3] || 0);

      const aportes =
        aportesPorMeta[id] || 0;

      return {
        sheetRow: index + 2,
        id: id,
        nome: String(row[1] || '').trim(),
        valorAlvo: Number(row[2] || 0),
        valorInicial:
          Number.isFinite(valorInicial)
            ? valorInicial
            : 0,
        dataAlvo:
          row[4] instanceof Date
            ? row[4]
            : null,
        prioridade:
          String(row[5] || '').trim(),
        status:
          String(row[6] || '').trim(),
        contaReferencia:
          String(row[7] || '').trim(),
        observacao:
          String(row[8] || '').trim(),
        criadoEm:
          row[9] instanceof Date
            ? row[9]
            : null,
        aportes:
          Math.round(aportes * 100) / 100,
        acumulado:
          Math.round(
            (
              (Number.isFinite(valorInicial)
                ? valorInicial
                : 0) +
              aportes
            ) * 100
          ) / 100
      };
    })
    .filter(meta =>
      meta.id &&
      meta.nome
    );
}

function metaAtiva_(meta) {
  return (
    normalizarTexto_(
      meta.status
    ) === 'ativa'
  );
}

function localizarMeta_(referencia, somenteAtiva) {
  const ref =
    normalizarTexto_(
      referencia
    );

  if (!ref) {
    return {
      ok: false,
      mensagem: 'Qual meta financeira voce quer usar?'
    };
  }

  let metas =
    lerMetas_();

  if (somenteAtiva) {
    metas =
      metas.filter(
        metaAtiva_
      );
  }

  const exatas =
    metas.filter(meta => {
      return (
        normalizarTexto_(
          meta.nome
        ) === ref
      );
    });

  if (exatas.length === 1) {
    return {
      ok: true,
      meta: exatas[0]
    };
  }

  const parciais =
    metas.filter(meta => {
      const nome =
        normalizarTexto_(
          meta.nome
        );

      return (
        nome.includes(ref) ||
        ref.includes(nome)
      );
    });

  if (parciais.length === 1) {
    return {
      ok: true,
      meta: parciais[0]
    };
  }

  if (parciais.length > 1) {
    return {
      ok: false,
      mensagem:
        'A referencia "' +
        referencia +
        '" corresponde a mais de uma meta: ' +
        parciais
          .map(meta =>
            meta.nome
          )
          .join(', ') +
        '. Informe o nome exato.'
    };
  }

  return {
    ok: false,
    mensagem:
      'Nao encontrei a meta "' +
      referencia +
      '".'
  };
}

function parseDataMetaOpcional_(texto) {
  const valor =
    String(texto || '').trim();

  if (!valor) {
    return null;
  }

  if (
    !/^\d{4}-\d{2}-\d{2}$/.test(
      valor
    )
  ) {
    return null;
  }

  const data =
    parseIsoDate_(valor);

  if (
    !data ||
    isNaN(
      data.getTime()
    )
  ) {
    return null;
  }

  return data;
}

function processarCriacaoMeta_(tx, textoOriginal) {
  const nome =
    String(
      tx.nomeMeta || ''
    ).trim();

  const valorAlvo =
    Number(
      tx.valorAlvoMeta || 0
    );

  const valorInicial =
    Math.max(
      0,
      Number(
        tx.valorInicialMeta || 0
      )
    );

  const dataAlvo =
    parseDataMetaOpcional_(
      tx.dataAlvoMeta
    );

  const prioridade =
    [
      'Alta',
      'Media',
      'Baixa'
    ].includes(
      tx.prioridadeMeta
    )
      ? tx.prioridadeMeta
      : 'Media';

  if (!nome) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Qual e o nome ou objetivo da meta?'
    };
  }

  if (
    !Number.isFinite(valorAlvo) ||
    valorAlvo <= 0
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Qual e o valor alvo da meta?'
    };
  }

  if (
    dataAlvo &&
    dataAlvo.getTime() <
      new Date().setHours(0, 0, 0, 0)
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'A data alvo da meta nao pode estar no passado.'
    };
  }

  const existentes =
    lerMetas_()
      .filter(meta =>
        normalizarTexto_(
          meta.nome
        ) ===
        normalizarTexto_(
          nome
        ) &&
        ![
          'cancelada'
        ].includes(
          normalizarTexto_(
            meta.status
          )
        )
      );

  if (existentes.length) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Ja existe uma meta chamada "' +
        existentes[0].nome +
        '".'
    };
  }

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.GOALS
    );

  configurarMetas_(sheet);

  const status =
    valorInicial >= valorAlvo
      ? 'Concluida'
      : 'Ativa';

  const row = [
    Utilities.getUuid(),
    safeText_(nome),
    valorAlvo,
    valorInicial,
    dataAlvo || '',
    prioridade,
    status,
    safeText_(
      tx.contaMeta || ''
    ),
    safeText_(
      tx.observacao || ''
    ),
    new Date()
  ];

  sheet.appendRow(row);

  const rowIndex =
    sheet.getLastRow();

  sheet
    .getRange(
      rowIndex,
      3,
      1,
      2
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      rowIndex,
      5
    )
    .setNumberFormat(
      'dd/MM/yyyy'
    );

  sheet
    .getRange(
      rowIndex,
      10
    )
    .setNumberFormat(
      'dd/MM/yyyy HH:mm'
    );

  atualizarResumoMetas_();

  let mensagem =
    'Meta criada · ' +
    nome +
    ' · alvo ' +
    formatarBRL_(
      valorAlvo
    );

  if (valorInicial > 0) {
    mensagem +=
      ' · ja acumulado ' +
      formatarBRL_(
        valorInicial
      );
  }

  if (dataAlvo) {
    mensagem +=
      ' · prazo ' +
      formatarDataBR_(
        dataAlvo
      );
  }

  if (
    status ===
    'Concluida'
  ) {
    mensagem +=
      ' · status Concluida';
  }

  return {
    ok: true,
    mensagem: mensagem,
    linhaMeta: rowIndex
  };
}

function processarAporteMeta_(tx, textoOriginal) {
  const result =
    localizarMeta_(
      tx.nomeMeta,
      true
    );

  if (!result.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: result.mensagem
    };
  }

  const meta =
    result.meta;

  const valor =
    Number(
      tx.valorAporteMeta ||
      tx.valor ||
      0
    );

  if (
    !Number.isFinite(valor) ||
    valor <= 0
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Qual foi o valor do aporte para a meta?'
    };
  }

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.GOAL_CONTRIBUTIONS
    );

  configurarAportesMetas_(sheet);

  const data =
    parseDataMetaOpcional_(
      tx.data
    ) ||
    new Date();

  const row = [
    Utilities.getUuid(),
    data,
    meta.id,
    meta.nome,
    valor,
    safeText_(
      tx.contaMeta ||
      tx.conta ||
      ''
    ),
    safeText_(
      tx.observacao ||
      'Aporte de acompanhamento da meta; nao altera saldo bancario.'
    ),
    safeText_(
      textoOriginal
    ),
    new Date()
  ];

  sheet.appendRow(row);

  const rowIndex =
    sheet.getLastRow();

  sheet
    .getRange(
      rowIndex,
      2
    )
    .setNumberFormat(
      'dd/MM/yyyy'
    );

  sheet
    .getRange(
      rowIndex,
      5
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      rowIndex,
      9
    )
    .setNumberFormat(
      'dd/MM/yyyy HH:mm'
    );

  const novoAcumulado =
    Math.round(
      (
        meta.acumulado +
        valor
      ) * 100
    ) / 100;

  if (
    novoAcumulado >=
    meta.valorAlvo
  ) {
    const goalsSheet =
      ss.getSheetByName(
        FINANCE_AI.SHEETS.GOALS
      );

    goalsSheet
      .getRange(
        meta.sheetRow,
        7
      )
      .setValue(
        'Concluida'
      );
  }

  atualizarResumoMetas_();

  const restante =
    Math.max(
      0,
      Math.round(
        (
          meta.valorAlvo -
          novoAcumulado
        ) * 100
      ) / 100
    );

  return {
    ok: true,
    mensagem:
      'Aporte registrado em ' +
      meta.nome +
      ' · ' +
      formatarBRL_(valor) +
      ' · acumulado ' +
      formatarBRL_(
        novoAcumulado
      ) +
      (
        restante > 0
          ? ' · faltam ' +
            formatarBRL_(
              restante
            )
          : ' · meta concluida'
      ) +
      '. Observacao: este aporte acompanha a meta e nao movimenta o saldo bancario.',
    linhaAporte: rowIndex
  };
}

function processarConsultaMetas_(tx) {
  atualizarResumoMetas_();

  const metas =
    lerMetas_();

  if (!metas.length) {
    return {
      ok: true,
      mensagem: 'Nenhuma meta financeira esta cadastrada.'
    };
  }

  const consulta =
    tx.consultaMeta;

  const ativas =
    metas.filter(
      metaAtiva_
    );

  if (
    consulta ===
    'Resumo'
  ) {
    const valorAlvo =
      Math.round(
        ativas.reduce(
          (sum, meta) =>
            sum + meta.valorAlvo,
          0
        ) * 100
      ) / 100;

    const acumulado =
      Math.round(
        ativas.reduce(
          (sum, meta) =>
            sum + Math.min(
              meta.acumulado,
              meta.valorAlvo
            ),
          0
        ) * 100
      ) / 100;

    const restante =
      Math.max(
        0,
        Math.round(
          (
            valorAlvo -
            acumulado
          ) * 100
        ) / 100
      );

    return {
      ok: true,
      mensagem:
        'Metas ativas: ' +
        ativas.length +
        ' · alvo total ' +
        formatarBRL_(
          valorAlvo
        ) +
        ' · acumulado ' +
        formatarBRL_(
          acumulado
        ) +
        ' · restante ' +
        formatarBRL_(
          restante
        ) +
        '.'
    };
  }

  if (
    consulta ===
    'ListarAtivas'
  ) {
    if (!ativas.length) {
      return {
        ok: true,
        mensagem: 'Nao ha metas ativas.'
      };
    }

    const lista =
      ativas
        .map(meta => {
          const restante =
            Math.max(
              0,
              meta.valorAlvo -
              meta.acumulado
            );

          return (
            meta.nome +
            ': ' +
            formatarBRL_(
              meta.acumulado
            ) +
            ' de ' +
            formatarBRL_(
              meta.valorAlvo
            ) +
            ' (faltam ' +
            formatarBRL_(
              restante
            ) +
            ')'
          );
        })
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Metas ativas: ' +
        lista +
        '.'
    };
  }

  if (
    consulta ===
    'Detalhe' ||
    consulta ===
    'AporteNecessario'
  ) {
    const result =
      localizarMeta_(
        tx.nomeMeta,
        false
      );

    if (!result.ok) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem: result.mensagem
      };
    }

    const meta =
      result.meta;

    const restante =
      Math.max(
        0,
        Math.round(
          (
            meta.valorAlvo -
            meta.acumulado
          ) * 100
        ) / 100
      );

    const progresso =
      meta.valorAlvo > 0
        ? Math.min(
            1,
            meta.acumulado /
            meta.valorAlvo
          )
        : 0;

    const aporteMensal =
      calcularAporteMensalMeta_(
        meta,
        new Date()
      );

    let mensagem =
      meta.nome +
      ': acumulado ' +
      formatarBRL_(
        meta.acumulado
      ) +
      ' de ' +
      formatarBRL_(
        meta.valorAlvo
      ) +
      ' (' +
      (
        progresso * 100
      ).toFixed(1)
        .replace('.', ',') +
      '%). Restante: ' +
      formatarBRL_(
        restante
      ) +
      '.';

    if (meta.dataAlvo) {
      mensagem +=
        ' Prazo: ' +
        formatarDataBR_(
          meta.dataAlvo
        ) +
        '.';

      if (
        restante > 0 &&
        aporteMensal !== null
      ) {
        mensagem +=
          ' Aporte mensal estimado para chegar ao prazo: ' +
          formatarBRL_(
            aporteMensal
          ) +
          '.';
      }
    } else if (
      consulta ===
      'AporteNecessario'
    ) {
      mensagem +=
        ' A meta nao possui data alvo, entao nao ha aporte mensal necessario calculavel.';
    }

    return {
      ok: true,
      mensagem: mensagem
    };
  }

  return {
    ok: false,
    mensagem: 'Consulta de metas nao reconhecida.'
  };
}

function processarStatusMeta_(tx) {
  const result =
    localizarMeta_(
      tx.nomeMeta,
      false
    );

  if (!result.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: result.mensagem
    };
  }

  const meta =
    result.meta;

  const status =
    String(
      tx.statusMeta || ''
    ).trim();

  if (
    ![
      'Ativa',
      'Pausada',
      'Cancelada'
    ].includes(status)
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Informe se deseja ativar, pausar ou cancelar a meta.'
    };
  }

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.GOALS
    );

  sheet
    .getRange(
      meta.sheetRow,
      7
    )
    .setValue(
      status
    );

  atualizarResumoMetas_();

  return {
    ok: true,
    mensagem:
      'Meta ' +
      meta.nome +
      ' agora esta ' +
      status.toLowerCase() +
      '.'
  };
}

function calcularMesesRestantesMeta_(dataReferencia, dataAlvo) {
  if (!(dataAlvo instanceof Date)) {
    return null;
  }

  const hoje =
    new Date(
      dataReferencia.getFullYear(),
      dataReferencia.getMonth(),
      dataReferencia.getDate(),
      12,
      0,
      0
    );

  const alvo =
    new Date(
      dataAlvo.getFullYear(),
      dataAlvo.getMonth(),
      dataAlvo.getDate(),
      12,
      0,
      0
    );

  if (
    alvo.getTime() <
    hoje.getTime()
  ) {
    return 0;
  }

  return (
    (
      alvo.getFullYear() -
      hoje.getFullYear()
    ) * 12 +
    (
      alvo.getMonth() -
      hoje.getMonth()
    ) +
    1
  );
}

function calcularAporteMensalMeta_(meta, dataReferencia) {
  const restante =
    Math.max(
      0,
      meta.valorAlvo -
      meta.acumulado
    );

  if (restante <= 0) {
    return 0;
  }

  if (!(meta.dataAlvo instanceof Date)) {
    return null;
  }

  const meses =
    calcularMesesRestantesMeta_(
      dataReferencia,
      meta.dataAlvo
    );

  if (
    meses === null
  ) {
    return null;
  }

  if (meses <= 0) {
    return restante;
  }

  return (
    Math.round(
      (
        restante /
        meses
      ) * 100
    ) / 100
  );
}

function atualizarResumoMetas_() {
  const ss =
    getFinanceSpreadsheet_();

  const summarySheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.GOAL_SUMMARY
    );

  configurarResumoMetas_(
    summarySheet
  );

  const metas =
    lerMetas_();

  if (!metas.length) {
    return;
  }

  const hoje =
    new Date();

  const ativas =
    metas.filter(
      metaAtiva_
    );

  const totalAlvo =
    Math.round(
      ativas.reduce(
        (sum, meta) =>
          sum + meta.valorAlvo,
        0
      ) * 100
    ) / 100;

  const totalAcumulado =
    Math.round(
      ativas.reduce(
        (sum, meta) =>
          sum +
          Math.min(
            meta.acumulado,
            meta.valorAlvo
          ),
        0
      ) * 100
    ) / 100;

  const totalRestante =
    Math.max(
      0,
      Math.round(
        (
          totalAlvo -
          totalAcumulado
        ) * 100
      ) / 100
    );

  const totalMensal =
    Math.round(
      ativas.reduce(
        (sum, meta) => {
          const aporte =
            calcularAporteMensalMeta_(
              meta,
              hoje
            );

          return (
            sum +
            (
              aporte === null
                ? 0
                : aporte
            )
          );
        },
        0
      ) * 100
    ) / 100;

  summarySheet
    .getRange('B4')
    .setValue(
      ativas.length
    );

  summarySheet
    .getRange('B5')
    .setValue(
      totalAlvo
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  summarySheet
    .getRange('B6')
    .setValue(
      totalAcumulado
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  summarySheet
    .getRange('B7')
    .setValue(
      totalRestante
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  summarySheet
    .getRange('B8')
    .setValue(
      totalMensal
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  const rows =
    metas
      .map(meta => {
        const restante =
          Math.max(
            0,
            Math.round(
              (
                meta.valorAlvo -
                meta.acumulado
              ) * 100
            ) / 100
          );

        const progresso =
          meta.valorAlvo > 0
            ? Math.min(
                1,
                meta.acumulado /
                meta.valorAlvo
              )
            : 0;

        let diasRestantes = '';

        if (
          meta.dataAlvo instanceof Date
        ) {
          const hojeZero =
            new Date(
              hoje.getFullYear(),
              hoje.getMonth(),
              hoje.getDate(),
              0,
              0,
              0
            );

          const alvoZero =
            new Date(
              meta.dataAlvo.getFullYear(),
              meta.dataAlvo.getMonth(),
              meta.dataAlvo.getDate(),
              0,
              0,
              0
            );

          diasRestantes =
            Math.ceil(
              (
                alvoZero.getTime() -
                hojeZero.getTime()
              ) /
              (
                1000 *
                60 *
                60 *
                24
              )
            );
        }

        const aporteMensal =
          calcularAporteMensalMeta_(
            meta,
            hoje
          );

        let situacao =
          meta.status ||
          'Ativa';

        if (
          meta.acumulado >=
          meta.valorAlvo
        ) {
          situacao =
            'Concluida';
        } else if (
          normalizarTexto_(
            meta.status
          ) === 'cancelada'
        ) {
          situacao =
            'Cancelada';
        } else if (
          normalizarTexto_(
            meta.status
          ) === 'pausada'
        ) {
          situacao =
            'Pausada';
        } else if (
          meta.dataAlvo instanceof Date &&
          diasRestantes < 0
        ) {
          situacao =
            'Atrasada';
        } else if (
          !meta.dataAlvo
        ) {
          situacao =
            'Sem prazo';
        } else {
          situacao =
            'Em andamento';
        }

        return [
          meta.nome,
          meta.valorAlvo,
          meta.acumulado,
          restante,
          progresso,
          meta.dataAlvo || '',
          diasRestantes,
          aporteMensal === null
            ? ''
            : aporteMensal,
          situacao
        ];
      })
      .sort((a, b) => {
        const aConcluida =
          a[8] === 'Concluida'
            ? 1
            : 0;

        const bConcluida =
          b[8] === 'Concluida'
            ? 1
            : 0;

        if (
          aConcluida !==
          bConcluida
        ) {
          return (
            aConcluida -
            bConcluida
          );
        }

        return (
          String(a[0])
            .localeCompare(
              String(b[0])
            )
        );
      });

  if (rows.length) {
    summarySheet
      .getRange(
        11,
        1,
        rows.length,
        9
      )
      .setValues(rows);

    summarySheet
      .getRange(
        11,
        2,
        rows.length,
        3
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );

    summarySheet
      .getRange(
        11,
        5,
        rows.length,
        1
      )
      .setNumberFormat(
        '0.0%'
      );

    summarySheet
      .getRange(
        11,
        6,
        rows.length,
        1
      )
      .setNumberFormat(
        'dd/MM/yyyy'
      );

    summarySheet
      .getRange(
        11,
        8,
        rows.length,
        1
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );
  }
}

function atualizarAnaliseInteligente() {
  atualizarResumoFinanceiro_();

  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    'Analise inteligente atualizada.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function calcularContextoAnalitico_() {
  const ss =
    getFinanceSpreadsheet_();

  const agora =
    new Date();

  const inicioMes =
    new Date(
      agora.getFullYear(),
      agora.getMonth(),
      1,
      0,
      0,
      0
    );

  const fimMes =
    new Date(
      agora.getFullYear(),
      agora.getMonth() + 1,
      1,
      0,
      0,
      0
    );

  const fim30Dias =
    new Date(
      agora.getFullYear(),
      agora.getMonth(),
      agora.getDate() + 30,
      23,
      59,
      59
    );

  let receitas = 0;
  let despesas = 0;
  let despesasAteHoje = 0;
  let despesasFuturasMes = 0;
  let despesasFuturas30 = 0;

  const categorias = {};

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (
    txSheet &&
    txSheet.getLastRow() >= 2
  ) {
    const rows =
      txSheet
        .getRange(
          2,
          1,
          txSheet.getLastRow() - 1,
          16
        )
        .getValues();

    rows.forEach(row => {
      const data =
        row[1] instanceof Date
          ? row[1]
          : null;

      const tipo =
        String(row[2] || '');

      const categoria =
        String(row[4] || '').trim();

      const valor =
        Number(row[5] || 0);

      if (
        !data ||
        !Number.isFinite(valor) ||
        valor <= 0
      ) {
        return;
      }

      const noMes =
        data.getTime() >=
          inicioMes.getTime() &&
        data.getTime() <
          fimMes.getTime();

      if (noMes) {
        if (tipo === 'Receita') {
          receitas += valor;
        } else if (tipo === 'Despesa') {
          despesas += valor;

          if (
            data.getTime() <=
            agora.getTime()
          ) {
            despesasAteHoje +=
              valor;
          } else {
            despesasFuturasMes +=
              valor;
          }

          const key =
            categoria ||
            'Sem categoria';

          categorias[key] =
            (categorias[key] || 0) +
            valor;
        }
      }

      if (
        tipo === 'Despesa' &&
        data.getTime() >
          agora.getTime() &&
        data.getTime() <=
          fim30Dias.getTime()
      ) {
        despesasFuturas30 +=
          valor;
      }
    });
  }

  const rankingCategorias =
    Object.keys(categorias)
      .map(nome => ({
        categoria: nome,
        valor:
          Math.round(
            categorias[nome] * 100
          ) / 100
      }))
      .sort((a, b) =>
        b.valor - a.valor
      );

  const maiorCategoria =
    rankingCategorias[0] || {
      categoria: 'Sem dados',
      valor: 0
    };

  let saldoContas = 0;

  const balancesSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.BALANCES
    );

  if (
    balancesSheet &&
    balancesSheet.getLastRow() >= 2
  ) {
    const rows =
      balancesSheet
        .getRange(
          2,
          1,
          balancesSheet.getLastRow() - 1,
          9
        )
        .getValues();

    saldoContas =
      rows.reduce(
        (sum, row) => {
          const valor =
            Number(row[7] || 0);

          return (
            sum +
            (
              Number.isFinite(valor)
                ? valor
                : 0
            )
          );
        },
        0
      );
  }

  let faturasAbertas = 0;
  let faturas30Dias = 0;

  const invoiceSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.INVOICES
    );

  if (
    invoiceSheet &&
    invoiceSheet.getLastRow() >= 2
  ) {
    const rows =
      invoiceSheet
        .getRange(
          2,
          1,
          invoiceSheet.getLastRow() - 1,
          9
        )
        .getValues();

    rows.forEach(row => {
      const vencimento =
        row[2] instanceof Date
          ? row[2]
          : null;

      const saldo =
        Number(row[5] || 0);

      if (
        !Number.isFinite(saldo) ||
        saldo <= 0
      ) {
        return;
      }

      faturasAbertas +=
        saldo;

      if (
        vencimento &&
        vencimento.getTime() >=
          agora.getTime() &&
        vencimento.getTime() <=
          fim30Dias.getTime()
      ) {
        faturas30Dias +=
          saldo;
      }
    });
  }

  let assinaturasMensais = 0;

  const subscriptionsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.SUBSCRIPTIONS
    );

  if (
    subscriptionsSheet &&
    subscriptionsSheet.getLastRow() >= 2
  ) {
    const rows =
      subscriptionsSheet
        .getRange(
          2,
          1,
          subscriptionsSheet.getLastRow() - 1,
          15
        )
        .getValues();

    rows.forEach(row => {
      const valor =
        Number(row[4] || 0);

      const frequencia =
        normalizarTexto_(row[5]);

      const status =
        normalizarTexto_(row[9]);

      if (
        ![
          'ativa',
          'sim'
        ].includes(status)
      ) {
        return;
      }

      if (
        !Number.isFinite(valor) ||
        valor <= 0
      ) {
        return;
      }

      if (frequencia === 'mensal') {
        assinaturasMensais +=
          valor;
      } else if (
        frequencia === 'anual'
      ) {
        assinaturasMensais +=
          valor / 12;
      }
    });
  }

  let aporteMetasMensal = 0;

  const goalSummary =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.GOAL_SUMMARY
    );

  if (goalSummary) {
    aporteMetasMensal =
      Number(
        goalSummary
          .getRange('B8')
          .getValue() || 0
      );
  }

  let orcamentosEstourados = 0;

  const budgetSummary =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.BUDGET_SUMMARY
    );

  if (
    budgetSummary &&
    budgetSummary.getLastRow() >= 6
  ) {
    const statuses =
      budgetSummary
        .getRange(
          6,
          6,
          budgetSummary.getLastRow() - 5,
          1
        )
        .getValues();

    orcamentosEstourados =
      statuses.filter(row =>
        String(row[0] || '') ===
        'Acima do limite'
      ).length;
  }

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

  const situacao =
    classificarSituacaoFinanceira_({
      receitas: receitas,
      despesas: despesas,
      resultado: resultado,
      saldoContas: saldoContas,
      faturasAbertas: faturasAbertas,
      orcamentosEstourados:
        orcamentosEstourados
    });

  return {
    receitas:
      Math.round(receitas * 100) / 100,
    despesas:
      Math.round(despesas * 100) / 100,
    despesasAteHoje:
      Math.round(despesasAteHoje * 100) / 100,
    despesasFuturasMes:
      Math.round(despesasFuturasMes * 100) / 100,
    despesasFuturas30:
      Math.round(despesasFuturas30 * 100) / 100,
    resultado: resultado,
    taxaPoupanca: taxaPoupanca,
    saldoContas:
      Math.round(saldoContas * 100) / 100,
    faturasAbertas:
      Math.round(faturasAbertas * 100) / 100,
    faturas30Dias:
      Math.round(faturas30Dias * 100) / 100,
    assinaturasMensais:
      Math.round(assinaturasMensais * 100) / 100,
    aporteMetasMensal:
      Math.round(aporteMetasMensal * 100) / 100,
    orcamentosEstourados:
      orcamentosEstourados,
    maiorCategoria:
      maiorCategoria,
    rankingCategorias:
      rankingCategorias,
    situacao: situacao,
    resumoParaIA: {
      receitasMes:
        Math.round(receitas * 100) / 100,
      despesasMes:
        Math.round(despesas * 100) / 100,
      despesasAteHoje:
        Math.round(despesasAteHoje * 100) / 100,
      despesasFuturasMes:
        Math.round(despesasFuturasMes * 100) / 100,
      resultadoMes:
        resultado,
      taxaPoupancaPercentual:
        Math.round(
          taxaPoupanca * 1000
        ) / 10,
      saldoTotalContas:
        Math.round(saldoContas * 100) / 100,
      faturasAbertas:
        Math.round(faturasAbertas * 100) / 100,
      faturas30Dias:
        Math.round(faturas30Dias * 100) / 100,
      assinaturasMensais:
        Math.round(assinaturasMensais * 100) / 100,
      aporteMensalMetas:
        Math.round(aporteMetasMensal * 100) / 100,
      orcamentosAcimaLimite:
        orcamentosEstourados,
      maiorCategoria:
        maiorCategoria
    }
  };
}

function classificarSituacaoFinanceira_(dados) {
  if (
    dados.receitas <= 0 &&
    dados.despesas <= 0
  ) {
    return 'Dados insuficientes';
  }

  if (
    dados.resultado < 0 ||
    dados.orcamentosEstourados >= 2
  ) {
    return 'Atencao';
  }

  if (
    dados.receitas > 0 &&
    dados.resultado /
      dados.receitas >=
      0.2 &&
    dados.orcamentosEstourados === 0
  ) {
    return 'Saudavel';
  }

  return 'Estavel';
}

function gerarInsightsAutomaticos_(analise) {
  const insights = [];

  if (
    analise.receitas <= 0 &&
    analise.despesas <= 0
  ) {
    return [
      'Ainda nao ha movimentacoes suficientes no mes para uma analise relevante.'
    ];
  }

  if (analise.resultado < 0) {
    insights.push(
      'As despesas do mes superam as receitas em ' +
      formatarBRL_(
        Math.abs(
          analise.resultado
        )
      ) +
      '.'
    );
  } else if (
    analise.receitas > 0
  ) {
    insights.push(
      'O resultado conhecido do mes esta positivo em ' +
      formatarBRL_(
        analise.resultado
      ) +
      ', equivalente a ' +
      (
        analise.taxaPoupanca *
        100
      )
        .toFixed(1)
        .replace('.', ',') +
      '% das receitas registradas.'
    );
  }

  if (
    analise.maiorCategoria &&
    analise.maiorCategoria.valor > 0
  ) {
    insights.push(
      'A maior categoria de despesa no mes e ' +
      analise.maiorCategoria.categoria +
      ', com ' +
      formatarBRL_(
        analise.maiorCategoria.valor
      ) +
      '.'
    );
  }

  if (
    analise.orcamentosEstourados > 0
  ) {
    insights.push(
      analise.orcamentosEstourados +
      ' categoria(s) estao acima do orcamento mensal.'
    );
  }

  if (
    analise.faturas30Dias > 0
  ) {
    insights.push(
      'Ha ' +
      formatarBRL_(
        analise.faturas30Dias
      ) +
      ' em faturas abertas com vencimento nos proximos 30 dias.'
    );
  }

  if (
    analise.despesasFuturasMes > 0
  ) {
    insights.push(
      'Ainda existem ' +
      formatarBRL_(
        analise.despesasFuturasMes
      ) +
      ' em despesas ja registradas para o restante do mes.'
    );
  }

  if (
    analise.assinaturasMensais > 0
  ) {
    insights.push(
      'As assinaturas ativas representam aproximadamente ' +
      formatarBRL_(
        analise.assinaturasMensais
      ) +
      ' por mes.'
    );
  }

  return insights;
}

function atualizarAnalises_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.ANALYTICS
    );

  configurarAnalises_(
    sheet
  );

  const analise =
    calcularContextoAnalitico_();

  sheet
    .getRange('B6:B14')
    .setValues([
      [analise.receitas],
      [analise.despesas],
      [analise.resultado],
      [analise.taxaPoupanca],
      [analise.saldoContas],
      [analise.faturasAbertas],
      [analise.assinaturasMensais],
      [analise.aporteMetasMensal],
      [analise.orcamentosEstourados]
    ]);

  sheet
    .getRange('B6:B8')
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange('B9')
    .setNumberFormat(
      '0.0%'
    );

  sheet
    .getRange('B10:B13')
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange('E6:E11')
    .setValues([
      [analise.maiorCategoria.categoria],
      [analise.maiorCategoria.valor],
      [analise.despesasFuturasMes],
      [analise.despesasFuturas30],
      [analise.faturas30Dias],
      [analise.situacao]
    ]);

  sheet
    .getRange('E7:E10')
    .setNumberFormat(
      'R$ #,##0.00'
    );

  const insights =
    gerarInsightsAutomaticos_(
      analise
    );

  if (insights.length) {
    insights.forEach((texto, index) => {
      const row =
        18 + index;

      sheet
        .getRange(
          row,
          1,
          1,
          5
        )
        .merge();

      sheet
        .getRange(
          row,
          1
        )
        .setValue(
          '• ' + texto
        );
    });
  }
}

function processarConsultaFinanceira_(tx) {
  const analise =
    calcularContextoAnalitico_();

  const consulta =
    tx.consultaFinanceira;

  if (consulta === 'ResumoMes') {
    return {
      ok: true,
      mensagem:
        'Resumo do mes: receitas ' +
        formatarBRL_(analise.receitas) +
        ' · despesas registradas para o mes ' +
        formatarBRL_(analise.despesas) +
        ' · resultado conhecido ' +
        formatarBRL_(analise.resultado) +
        ' · taxa de poupanca sobre as receitas registradas ' +
        (analise.taxaPoupanca * 100)
          .toFixed(1)
          .replace('.', ',') +
        '% · saldo total em contas ' +
        formatarBRL_(analise.saldoContas) +
        '.'
    };
  }

  if (consulta === 'GastosPorCategoria') {
    if (!analise.rankingCategorias.length) {
      return {
        ok: true,
        mensagem:
          'Ainda nao ha despesas categorizadas neste mes.'
      };
    }

    const top =
      analise.rankingCategorias
        .slice(0, 5)
        .map((item, index) =>
          (index + 1) +
          '. ' +
          item.categoria +
          ' ' +
          formatarBRL_(item.valor)
        )
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Maiores gastos do mes: ' +
        top +
        '.'
    };
  }

  if (consulta === 'CompromissosFuturos') {
    return {
      ok: true,
      mensagem:
        'Compromissos conhecidos: ' +
        formatarBRL_(analise.despesasFuturas30) +
        ' em despesas com data futura nos proximos 30 dias e ' +
        formatarBRL_(analise.faturas30Dias) +
        ' em faturas abertas com vencimento no periodo. As assinaturas ativas equivalem a ' +
        formatarBRL_(analise.assinaturasMensais) +
        ' por mes. Os valores sao apresentados separadamente para evitar dupla contagem.'
    };
  }

  if (consulta === 'ProjecaoMes') {
    const forecast =
      calcularForecastFinanceiro_();

    const mes =
      forecast.meses[0];

    return {
      ok: true,
      mensagem:
        'Forecast do mes ' +
        mes.competencia +
        ': despesas conhecidas ' +
        formatarBRL_(mes.despesasConhecidas) +
        ' · recorrencias futuras ' +
        formatarBRL_(mes.recorrenciasFuturas) +
        ' · gasto variavel adicional estimado ' +
        formatarBRL_(mes.variavelAdicional) +
        ' · despesa total estimada ' +
        formatarBRL_(mes.despesaTotalEstimada) +
        ' · resultado estimado ' +
        formatarBRL_(mes.resultadoEstimado) +
        '. Confianca: ' +
        mes.confianca +
        '.'
    };
  }

  if (consulta === 'Forecast3Meses') {
    const forecast =
      calcularForecastFinanceiro_();

    const lista =
      forecast.meses
        .map(mes =>
          mes.competencia +
          ': despesas estimadas ' +
          formatarBRL_(mes.despesaTotalEstimada) +
          ', receitas previstas ' +
          formatarBRL_(mes.receitasPrevistas) +
          ', resultado ' +
          formatarBRL_(mes.resultadoEstimado)
        )
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Forecast de 3 meses: ' +
        lista +
        '. Confianca geral: ' +
        forecast.confianca +
        '.'
    };
  }

  if (consulta === 'SaldoProjetado') {
    const forecast =
      calcularForecastFinanceiro_();

    const lista =
      forecast.meses
        .map(mes =>
          mes.competencia +
          ': ' +
          formatarBRL_(mes.saldoCompromissos)
        )
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Saldo apos compromissos conhecidos: ' +
        lista +
        '. Esse saldo considera entradas conhecidas, saidas imediatas e faturas previstas; o gasto variavel futuro fica fora do saldo porque o meio de pagamento ainda nao e conhecido.'
    };
  }

  if (consulta === 'FaturasFuturas') {
    const forecast =
      calcularForecastFinanceiro_();

    const lista =
      forecast.meses
        .map(mes =>
          mes.competencia +
          ': ' +
          formatarBRL_(mes.faturasPrevistas)
        )
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Faturas previstas: ' +
        lista +
        '. O valor combina faturas ja conhecidas com cobrancas recorrentes no credito ainda nao geradas.'
    };
  }

  if (consulta === 'ComparacaoMensal') {
    const padroes =
      calcularPadroesFinanceiros_();

    if (padroes.gastoAnteriorComparavel <= 0) {
      return {
        ok: true,
        mensagem:
          'Ainda nao ha dados suficientes no mesmo periodo do mes anterior para uma comparacao confiavel.'
      };
    }

    const variacao =
      padroes.variacaoTotal || 0;

    const direcao =
      variacao > 0
        ? 'acima'
        : variacao < 0
          ? 'abaixo'
          : 'igual';

    const destaques =
      padroes.mudancasCategorias
        .slice(0, 3)
        .map(item => {
          if (item.variacao === null) {
            return (
              item.categoria +
              ' apareceu como novo gasto em ' +
              formatarBRL_(item.atual)
            );
          }

          return (
            item.categoria +
            ' ' +
            (
              item.variacao >= 0
                ? 'subiu '
                : 'caiu '
            ) +
            Math.abs(item.variacao * 100)
              .toFixed(1)
              .replace('.', ',') +
            '%'
          );
        })
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Comparacao ate o mesmo dia do mes anterior: atual ' +
        formatarBRL_(padroes.gastoAtual) +
        ' · anterior ' +
        formatarBRL_(padroes.gastoAnteriorComparavel) +
        ' · gasto atual ' +
        Math.abs(variacao * 100)
          .toFixed(1)
          .replace('.', ',') +
        '% ' +
        direcao +
        '. ' +
        (
          destaques
            ? 'Destaques: ' + destaques + '.'
            : 'Sem mudancas relevantes por categoria.'
        )
    };
  }

  if (consulta === 'Anomalias') {
    const padroes =
      calcularPadroesFinanceiros_();

    if (!padroes.anomalias.length) {
      return {
        ok: true,
        mensagem:
          'Nenhum gasto deste mes foi marcado como anomalia com os criterios atuais. A deteccao exige historico suficiente da mesma descricao ou categoria.'
      };
    }

    const lista =
      padroes.anomalias
        .slice(0, 5)
        .map(item =>
          item.descricao +
          ' (' +
          item.categoria +
          '): ' +
          formatarBRL_(item.valor) +
          ' versus referencia historica de ' +
          formatarBRL_(item.referencia)
        )
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Possiveis gastos fora do padrao: ' +
        lista +
        '. Sao sinais estatisticos simples, nao erros confirmados.'
    };
  }

  if (consulta === 'Tendencias') {
    const padroes =
      calcularPadroesFinanceiros_();

    const partes = [
      'Tendencia da fatura: ' +
      padroes.tendenciaFatura +
      '.'
    ];

    if (padroes.mudancasCategorias.length) {
      partes.push(
        'Categorias com maior mudanca: ' +
        padroes.mudancasCategorias
          .slice(0, 4)
          .map(item => {
            if (item.variacao === null) {
              return (
                item.categoria +
                ' novo gasto ' +
                formatarBRL_(item.atual)
              );
            }

            return (
              item.categoria +
              ' ' +
              (
                item.variacao >= 0
                  ? '+'
                  : ''
              ) +
              (item.variacao * 100)
                .toFixed(1)
                .replace('.', ',') +
              '%'
            );
          })
          .join('; ')
      );
    }

    if (padroes.mudancasDescricao.length) {
      partes.push(
        'Comportamentos por descricao: ' +
        padroes.mudancasDescricao
          .slice(0, 3)
          .map(item =>
            item.descricao +
            ' ' +
            (
              item.variacao === null
                ? 'novo'
                : (
                    (
                      item.variacao >= 0
                        ? '+'
                        : ''
                    ) +
                    (item.variacao * 100)
                      .toFixed(1)
                      .replace('.', ',') +
                    '%'
                  )
            )
          )
          .join('; ')
      );
    }

    return {
      ok: true,
      mensagem:
        partes.join(' ')
    };
  }

  if (consulta === 'RitmoOrcamentos') {
    const padroes =
      calcularPadroesFinanceiros_();

    if (!padroes.alertasOrcamento.length) {
      return {
        ok: true,
        mensagem:
          'Nenhum orcamento esta em ritmo acelerado ou proximo do limite pelos criterios atuais.'
      };
    }

    const lista =
      padroes.alertasOrcamento
        .map(item =>
          item.categoria +
          ': ' +
          (item.uso * 100)
            .toFixed(1)
            .replace('.', ',') +
          '% usado, enquanto ' +
          (item.ritmoEsperado * 100)
            .toFixed(1)
            .replace('.', ',') +
          '% do mes transcorreu (' +
          item.status +
          ')'
        )
        .join('; ');

    return {
      ok: true,
      mensagem:
        'Ritmo dos orcamentos: ' +
        lista +
        '.'
    };
  }

  if (
    consulta === 'Diagnostico' ||
    consulta === 'SaudeFinanceira'
  ) {
    const insights =
      gerarInsightsAutomaticos_(analise);

    const padroes =
      calcularPadroesFinanceiros_();

    if (
      padroes.variacaoTotal !== null &&
      padroes.gastoAnteriorComparavel > 0
    ) {
      insights.push(
        'Comparando ate o mesmo dia do mes anterior, as despesas estao ' +
        Math.abs(padroes.variacaoTotal * 100)
          .toFixed(1)
          .replace('.', ',') +
        '% ' +
        (
          padroes.variacaoTotal > 0
            ? 'maiores.'
            : padroes.variacaoTotal < 0
              ? 'menores.'
              : 'iguais.'
        )
      );
    }

    if (padroes.anomalias.length) {
      insights.push(
        padroes.anomalias.length +
        ' gasto(s) foram marcados como possiveis anomalias.'
      );
    }

    if (padroes.alertasOrcamento.length) {
      insights.push(
        padroes.alertasOrcamento.length +
        ' orcamento(s) exigem atencao pelo ritmo de consumo.'
      );
    }

    const forecast =
      calcularForecastFinanceiro_();

    if (forecast.meses.length) {
      insights.push(
        'O forecast do mes aponta despesa total estimada de ' +
        formatarBRL_(
          forecast.meses[0].despesaTotalEstimada
        ) +
        ' com confianca ' +
        forecast.confianca.toLowerCase() +
        '.'
      );
    }

    return {
      ok: true,
      mensagem:
        'Situacao geral: ' +
        analise.situacao +
        '. ' +
        insights.join(' ')
    };
  }

  return {
    ok: false,
    mensagem:
      'Consulta financeira nao reconhecida.'
  };
}

function mediana_(valores) {
  if (!valores.length) {
    return 0;
  }

  const ordenados =
    valores
      .slice()
      .sort((a, b) =>
        a - b
      );

  const meio =
    Math.floor(
      ordenados.length / 2
    );

  if (
    ordenados.length % 2
  ) {
    return ordenados[meio];
  }

  return (
    ordenados[meio - 1] +
    ordenados[meio]
  ) / 2;
}

function chaveMes_(data) {
  return Utilities.formatDate(
    data,
    FINANCE_AI.TIMEZONE,
    'yyyy-MM'
  );
}

function calcularPadroesFinanceiros_() {
  const ss =
    getFinanceSpreadsheet_();

  const agora =
    new Date();

  const hoje =
    new Date(
      agora.getFullYear(),
      agora.getMonth(),
      agora.getDate(),
      23,
      59,
      59
    );

  const inicioAtual =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      1,
      0,
      0,
      0
    );

  const inicioAnterior =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth() - 1,
      1,
      0,
      0,
      0
    );

  const ultimoDiaAnterior =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      0
    ).getDate();

  const diaComparavel =
    Math.min(
      hoje.getDate(),
      ultimoDiaAnterior
    );

  const fimComparavelAnterior =
    new Date(
      inicioAnterior.getFullYear(),
      inicioAnterior.getMonth(),
      diaComparavel,
      23,
      59,
      59
    );

  const inicioHistorico =
    new Date(
      inicioAtual.getFullYear(),
      inicioAtual.getMonth(),
      inicioAtual.getDate() - 120,
      0,
      0,
      0
    );

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  let rows = [];

  if (
    txSheet &&
    txSheet.getLastRow() >= 2
  ) {
    rows =
      txSheet
        .getRange(
          2,
          1,
          txSheet.getLastRow() - 1,
          16
        )
        .getValues();
  }

  const despesas = [];

  rows.forEach(row => {
    const data =
      row[1] instanceof Date
        ? row[1]
        : null;

    const tipo =
      String(row[2] || '');

    const valor =
      Number(row[5] || 0);

    if (
      !data ||
      tipo !== 'Despesa' ||
      !Number.isFinite(valor) ||
      valor <= 0
    ) {
      return;
    }

    despesas.push({
      data: data,
      descricao:
        String(row[3] || '').trim() ||
        'Sem descricao',
      categoria:
        String(row[4] || '').trim() ||
        'Sem categoria',
      valor: valor,
      meio:
        String(row[7] || ''),
      cartao:
        String(row[8] || '')
    });
  });

  const atual =
    despesas.filter(item => {
      return (
        item.data.getTime() >=
          inicioAtual.getTime() &&
        item.data.getTime() <=
          hoje.getTime()
      );
    });

  const anteriorComparavel =
    despesas.filter(item => {
      return (
        item.data.getTime() >=
          inicioAnterior.getTime() &&
        item.data.getTime() <=
          fimComparavelAnterior.getTime()
      );
    });

  const soma =
    lista =>
      Math.round(
        lista.reduce(
          (sum, item) =>
            sum + item.valor,
          0
        ) * 100
      ) / 100;

  const gastoAtual =
    soma(atual);

  const gastoAnteriorComparavel =
    soma(anteriorComparavel);

  const variacaoTotal =
    gastoAnteriorComparavel > 0
      ? (
          gastoAtual -
          gastoAnteriorComparavel
        ) /
        gastoAnteriorComparavel
      : null;

  const agrupar =
    (lista, getter) => {
      const groups = {};

      lista.forEach(item => {
        const nome =
          getter(item);

        const key =
          normalizarTexto_(nome);

        if (!key) {
          return;
        }

        if (!groups[key]) {
          groups[key] = {
            nome: nome,
            valor: 0
          };
        }

        groups[key].valor +=
          item.valor;
      });

      return groups;
    };

  const catAtual =
    agrupar(
      atual,
      item => item.categoria
    );

  const catAnterior =
    agrupar(
      anteriorComparavel,
      item => item.categoria
    );

  const categoryKeys =
    Array.from(
      new Set([
        ...Object.keys(catAtual),
        ...Object.keys(catAnterior)
      ])
    );

  const comparacaoCategorias =
    categoryKeys
      .map(key => {
        const atualValor =
          catAtual[key]
            ? catAtual[key].valor
            : 0;

        const anteriorValor =
          catAnterior[key]
            ? catAnterior[key].valor
            : 0;

        const diferenca =
          atualValor -
          anteriorValor;

        const variacao =
          anteriorValor > 0
            ? diferenca /
              anteriorValor
            : null;

        let sinal =
          'Estavel';

        if (
          anteriorValor === 0 &&
          atualValor > 0
        ) {
          sinal =
            'Novo gasto';
        } else if (
          variacao !== null &&
          variacao >= 0.20 &&
          diferenca >= 30
        ) {
          sinal =
            'Aumento';
        } else if (
          variacao !== null &&
          variacao <= -0.20 &&
          diferenca <= -30
        ) {
          sinal =
            'Reducao';
        }

        return {
          categoria:
            catAtual[key]
              ? catAtual[key].nome
              : catAnterior[key].nome,
          atual:
            Math.round(
              atualValor * 100
            ) / 100,
          anterior:
            Math.round(
              anteriorValor * 100
            ) / 100,
          diferenca:
            Math.round(
              diferenca * 100
            ) / 100,
          variacao:
            variacao,
          sinal: sinal
        };
      })
      .sort((a, b) =>
        Math.abs(
          b.diferenca
        ) -
        Math.abs(
          a.diferenca
        )
      );

  const descAtual =
    agrupar(
      atual,
      item => item.descricao
    );

  const descAnterior =
    agrupar(
      anteriorComparavel,
      item => item.descricao
    );

  const descKeys =
    Array.from(
      new Set([
        ...Object.keys(descAtual),
        ...Object.keys(descAnterior)
      ])
    );

  const mudancasDescricao =
    descKeys
      .map(key => {
        const atualValor =
          descAtual[key]
            ? descAtual[key].valor
            : 0;

        const anteriorValor =
          descAnterior[key]
            ? descAnterior[key].valor
            : 0;

        const diferenca =
          atualValor -
          anteriorValor;

        const variacao =
          anteriorValor > 0
            ? diferenca /
              anteriorValor
            : null;

        return {
          descricao:
            descAtual[key]
              ? descAtual[key].nome
              : descAnterior[key].nome,
          atual:
            Math.round(
              atualValor * 100
            ) / 100,
          anterior:
            Math.round(
              anteriorValor * 100
            ) / 100,
          diferenca:
            Math.round(
              diferenca * 100
            ) / 100,
          variacao: variacao
        };
      })
      .filter(item => {
        return (
          (
            item.variacao !== null &&
            Math.abs(
              item.variacao
            ) >= 0.25 &&
            Math.abs(
              item.diferenca
            ) >= 20
          ) ||
          (
            item.anterior === 0 &&
            item.atual >= 50
          )
        );
      })
      .sort((a, b) =>
        Math.abs(
          b.diferenca
        ) -
        Math.abs(
          a.diferenca
        )
      )
      .slice(0, 5);

  const historico =
    despesas.filter(item => {
      return (
        item.data.getTime() >=
          inicioHistorico.getTime() &&
        item.data.getTime() <
          inicioAtual.getTime()
      );
    });

  const anomalias = [];

  atual.forEach(item => {
    const descNorm =
      normalizarTexto_(
        item.descricao
      );

    const catNorm =
      normalizarTexto_(
        item.categoria
      );

    const histDescricao =
      historico
        .filter(hist =>
          normalizarTexto_(
            hist.descricao
          ) === descNorm
        )
        .map(hist =>
          hist.valor
        );

    const histCategoria =
      historico
        .filter(hist =>
          normalizarTexto_(
            hist.categoria
          ) === catNorm
        )
        .map(hist =>
          hist.valor
        );

    let referencia = 0;
    let criterio = '';
    let limiar = Infinity;

    if (
      histDescricao.length >= 2
    ) {
      referencia =
        mediana_(
          histDescricao
        );

      limiar =
        Math.max(
          referencia * 1.8,
          referencia + 20
        );

      criterio =
        'Mesma descricao';
    } else if (
      histCategoria.length >= 5
    ) {
      referencia =
        mediana_(
          histCategoria
        );

      limiar =
        Math.max(
          referencia * 3,
          referencia + 50
        );

      criterio =
        'Categoria';
    }

    if (
      Number.isFinite(limiar) &&
      item.valor >= limiar &&
      item.valor - referencia >= 20
    ) {
      anomalias.push({
        data: item.data,
        descricao:
          item.descricao,
        categoria:
          item.categoria,
        valor:
          Math.round(
            item.valor * 100
          ) / 100,
        referencia:
          Math.round(
            referencia * 100
          ) / 100,
        criterio: criterio
      });
    }
  });

  anomalias.sort((a, b) => {
    const fatorA =
      a.referencia > 0
        ? a.valor /
          a.referencia
        : 0;

    const fatorB =
      b.referencia > 0
        ? b.valor /
          b.referencia
        : 0;

    return fatorB - fatorA;
  });

  const diasNoMes =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth() + 1,
      0
    ).getDate();

  const ritmoEsperado =
    hoje.getDate() /
    diasNoMes;

  const budgetSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.BUDGETS
    );

  const alertasOrcamento = [];

  if (
    budgetSheet &&
    budgetSheet.getLastRow() >= 2
  ) {
    const budgets =
      budgetSheet
        .getRange(
          2,
          1,
          budgetSheet.getLastRow() - 1,
          3
        )
        .getValues();

    budgets.forEach(row => {
      const categoria =
        String(row[0] || '').trim();

      const limite =
        Number(row[1] || 0);

      const ativa =
        normalizarTexto_(row[2]);

      if (
        !categoria ||
        !Number.isFinite(limite) ||
        limite <= 0 ||
        ativa === 'nao'
      ) {
        return;
      }

      const key =
        normalizarTexto_(
          categoria
        );

      const gasto =
        catAtual[key]
          ? catAtual[key].valor
          : 0;

      const uso =
        gasto /
        limite;

      let status = '';

      if (uso > 1) {
        status =
          'Acima do limite';
      } else if (uso >= 0.9) {
        status =
          'Proximo do limite';
      } else if (
        uso >= 0.5 &&
        uso >
          ritmoEsperado + 0.20
      ) {
        status =
          'Ritmo acelerado';
      }

      if (status) {
        alertasOrcamento.push({
          categoria: categoria,
          limite:
            Math.round(
              limite * 100
            ) / 100,
          gasto:
            Math.round(
              gasto * 100
            ) / 100,
          uso: uso,
          ritmoEsperado:
            ritmoEsperado,
          status: status
        });
      }
    });
  }

  alertasOrcamento.sort((a, b) =>
    b.uso - a.uso
  );

  const creditByMonth = {};

  despesas.forEach(item => {
    if (
      item.meio !== 'Credito'
    ) {
      return;
    }

    const key =
      chaveMes_(
        item.data
      );

    creditByMonth[key] =
      (creditByMonth[key] || 0) +
      item.valor;
  });

  const mesesFatura = [];

  for (
    let offset = -3;
    offset <= 0;
    offset++
  ) {
    const data =
      new Date(
        hoje.getFullYear(),
        hoje.getMonth() + offset,
        1,
        12,
        0,
        0
      );

    const key =
      chaveMes_(data);

    mesesFatura.push({
      competencia: key,
      valor:
        Math.round(
          (
            creditByMonth[key] ||
            0
          ) * 100
        ) / 100
    });
  }

  mesesFatura.forEach((item, index) => {
    if (index === 0) {
      item.variacao =
        null;
      return;
    }

    const anterior =
      mesesFatura[
        index - 1
      ].valor;

    item.variacao =
      anterior > 0
        ? (
            item.valor -
            anterior
          ) /
          anterior
        : null;
  });

  let tendenciaFatura =
    'Dados insuficientes';

  const ultimosTres =
    mesesFatura.slice(-3);

  if (
    ultimosTres.every(item =>
      item.valor > 0
    )
  ) {
    const a =
      ultimosTres[0].valor;

    const b =
      ultimosTres[1].valor;

    const c =
      ultimosTres[2].valor;

    if (
      b > a * 1.05 &&
      c > b * 1.05
    ) {
      tendenciaFatura =
        'Crescimento por 3 meses';
    } else if (
      b < a * 0.95 &&
      c < b * 0.95
    ) {
      tendenciaFatura =
        'Queda por 3 meses';
    } else if (
      c > b * 1.15
    ) {
      tendenciaFatura =
        'Alta no ultimo mes';
    } else if (
      c < b * 0.85
    ) {
      tendenciaFatura =
        'Queda no ultimo mes';
    } else {
      tendenciaFatura =
        'Estavel';
    }
  }

  const mudancasCategorias =
    comparacaoCategorias
      .filter(item =>
        [
          'Aumento',
          'Reducao',
          'Novo gasto'
        ].includes(
          item.sinal
        )
      )
      .slice(0, 5);

  return {
    gastoAtual: gastoAtual,
    gastoAnteriorComparavel:
      gastoAnteriorComparavel,
    variacaoTotal:
      variacaoTotal,
    comparacaoCategorias:
      comparacaoCategorias,
    mudancasCategorias:
      mudancasCategorias,
    mudancasDescricao:
      mudancasDescricao,
    anomalias:
      anomalias.slice(0, 10),
    alertasOrcamento:
      alertasOrcamento,
    ritmoEsperado:
      ritmoEsperado,
    mesesFatura:
      mesesFatura,
    tendenciaFatura:
      tendenciaFatura,
    resumoParaIA: {
      gastoAtualAteHoje:
        gastoAtual,
      gastoAnteriorMesmoPeriodo:
        gastoAnteriorComparavel,
      variacaoPercentual:
        variacaoTotal === null
          ? null
          : Math.round(
              variacaoTotal * 1000
            ) / 10,
      mudancasCategorias:
        mudancasCategorias,
      mudancasDescricao:
        mudancasDescricao,
      quantidadeAnomalias:
        anomalias.length,
      anomalias:
        anomalias
          .slice(0, 5)
          .map(item => ({
            descricao:
              item.descricao,
            categoria:
              item.categoria,
            valor:
              item.valor,
            referencia:
              item.referencia
          })),
      orcamentosEmAlerta:
        alertasOrcamento
          .map(item => ({
            categoria:
              item.categoria,
            usoPercentual:
              Math.round(
                item.uso * 1000
              ) / 10,
            ritmoEsperadoPercentual:
              Math.round(
                item.ritmoEsperado * 1000
              ) / 10,
            status:
              item.status
          })),
      tendenciaFatura:
        tendenciaFatura,
      faturasPorMes:
        mesesFatura
    }
  };
}

function atualizarPadroes_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.PATTERNS
    );

  configurarPadroes_(
    sheet
  );

  const dados =
    calcularPadroesFinanceiros_();

  sheet
    .getRange('B4:B9')
    .setValues([
      [dados.gastoAtual],
      [dados.gastoAnteriorComparavel],
      [
        dados.variacaoTotal === null
          ? ''
          : dados.variacaoTotal
      ],
      [dados.anomalias.length],
      [dados.alertasOrcamento.length],
      [dados.tendenciaFatura]
    ]);

  if (
    dados.comparacaoCategorias.length
  ) {
    const rows =
      dados.comparacaoCategorias
        .slice(0, 15)
        .map(item => [
          item.categoria,
          item.atual,
          item.anterior,
          item.diferenca,
          item.variacao === null
            ? ''
            : item.variacao,
          item.sinal
        ]);

    sheet
      .getRange(
        13,
        1,
        rows.length,
        6
      )
      .setValues(rows);

    sheet
      .getRange(
        13,
        2,
        rows.length,
        3
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );

    sheet
      .getRange(
        13,
        5,
        rows.length,
        1
      )
      .setNumberFormat(
        '0.0%'
      );
  }

  if (
    dados.anomalias.length
  ) {
    const rows =
      dados.anomalias
        .slice(0, 8)
        .map(item => [
          item.criterio,
          item.data,
          item.descricao,
          item.categoria,
          item.valor,
          item.referencia
        ]);

    sheet
      .getRange(
        4,
        8,
        rows.length,
        6
      )
      .setValues(rows);

    sheet
      .getRange(
        4,
        9,
        rows.length,
        1
      )
      .setNumberFormat(
        'dd/MM/yyyy'
      );

    sheet
      .getRange(
        4,
        12,
        rows.length,
        2
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );
  }

  if (
    dados.alertasOrcamento.length
  ) {
    const rows =
      dados.alertasOrcamento
        .slice(0, 12)
        .map(item => [
          item.categoria,
          item.limite,
          item.gasto,
          item.uso,
          item.ritmoEsperado,
          item.status
        ]);

    sheet
      .getRange(
        13,
        8,
        rows.length,
        6
      )
      .setValues(rows);

    sheet
      .getRange(
        13,
        9,
        rows.length,
        2
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );

    sheet
      .getRange(
        13,
        11,
        rows.length,
        2
      )
      .setNumberFormat(
        '0.0%'
      );
  }

  if (
    dados.mesesFatura.length
  ) {
    const rows =
      dados.mesesFatura
        .map(item => [
          item.competencia,
          item.valor,
          item.variacao === null
            ? ''
            : item.variacao,
          item.competencia ===
            dados.mesesFatura[
              dados.mesesFatura.length - 1
            ].competencia
            ? dados.tendenciaFatura
            : ''
        ]);

    sheet
      .getRange(
        31,
        1,
        rows.length,
        4
      )
      .setValues(rows);

    sheet
      .getRange(
        31,
        2,
        rows.length,
        1
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );

    sheet
      .getRange(
        31,
        3,
        rows.length,
        1
      )
      .setNumberFormat(
        '0.0%'
      );
  }
}

function atualizarPrevisoes() {
  atualizarPrevisoes_();

  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    'Forecast financeiro atualizado.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function arredondarDinheiro_(valor) {
  return (
    Math.round(
      Number(valor || 0) * 100
    ) / 100
  );
}

function obterSaldoTotalContas_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.BALANCES
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return 0;
  }

  const rows =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        9
      )
      .getValues();

  return arredondarDinheiro_(
    rows.reduce(
      (sum, row) => {
        const valor =
          Number(row[7] || 0);

        return (
          sum +
          (
            Number.isFinite(valor)
              ? valor
              : 0
          )
        );
      },
      0
    )
  );
}

function gerarMesesForecast_(quantidade) {
  const hoje =
    new Date();

  const meses = [];

  for (
    let offset = 0;
    offset < quantidade;
    offset++
  ) {
    const inicio =
      new Date(
        hoje.getFullYear(),
        hoje.getMonth() + offset,
        1,
        0,
        0,
        0
      );

    const fim =
      new Date(
        inicio.getFullYear(),
        inicio.getMonth() + 1,
        1,
        0,
        0,
        0
      );

    meses.push({
      competencia:
        chaveMes_(inicio),
      inicio: inicio,
      fim: fim,
      receitasConhecidas: 0,
      despesasConhecidas: 0,
      despesasImediatasFuturas: 0,
      recorrenciasReceita: 0,
      recorrenciasDespesa: 0,
      recorrenciasImediatas: 0,
      recorrenciasCreditoFatura: 0,
      variavelAdicional: 0,
      faturasConhecidas: 0,
      faturasPrevistas: 0,
      despesaTotalEstimada: 0,
      resultadoEstimado: 0,
      saldoCompromissos: 0
    });
  }

  return meses;
}

function localizarMesForecast_(meses, data) {
  const chave =
    chaveMes_(data);

  return (
    meses.find(mes =>
      mes.competencia === chave
    ) ||
    null
  );
}

function calcularPerfilVariavel_() {
  const ss =
    getFinanceSpreadsheet_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  const hoje =
    new Date();

  const hojeFim =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      hoje.getDate(),
      23,
      59,
      59
    );

  const inicioMes =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      1,
      0,
      0,
      0
    );

  const gastosVariaveis = [];

  if (
    txSheet &&
    txSheet.getLastRow() >= 2
  ) {
    const rows =
      txSheet
        .getRange(
          2,
          1,
          txSheet.getLastRow() - 1,
          16
        )
        .getValues();

    rows.forEach(row => {
      const tipo =
        String(row[2] || '');

      const valor =
        Number(row[5] || 0);

      const meio =
        String(row[7] || '');

      const observacao =
        normalizarTexto_(
          row[10]
        );

      const dataFinanceira =
        row[1] instanceof Date
          ? row[1]
          : null;

      const dataCompra =
        row[15] instanceof Date
          ? row[15]
          : null;

      if (
        tipo !== 'Despesa' ||
        !Number.isFinite(valor) ||
        valor <= 0
      ) {
        return;
      }

      if (
        observacao.includes(
          'gerado automaticamente por recorrencia mensal'
        )
      ) {
        return;
      }

      const dataComportamento =
        meio === 'Credito' &&
        dataCompra
          ? dataCompra
          : dataFinanceira;

      if (
        !dataComportamento ||
        dataComportamento.getTime() >
          hojeFim.getTime()
      ) {
        return;
      }

      gastosVariaveis.push({
        data:
          dataComportamento,
        valor: valor
      });
    });
  }

  const atual =
    gastosVariaveis.filter(item => {
      return (
        item.data.getTime() >=
          inicioMes.getTime() &&
        item.data.getTime() <=
          hojeFim.getTime()
      );
    });

  const atualAteHoje =
    arredondarDinheiro_(
      atual.reduce(
        (sum, item) =>
          sum + item.valor,
        0
      )
    );

  const diasDecorridos =
    Math.max(
      1,
      hoje.getDate()
    );

  const diasMes =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth() + 1,
      0
    ).getDate();

  const ritmoProjetado =
    arredondarDinheiro_(
      (
        atualAteHoje /
        diasDecorridos
      ) *
      diasMes
    );

  const totaisHistoricos = [];

  for (
    let offset = -3;
    offset <= -1;
    offset++
  ) {
    const inicio =
      new Date(
        hoje.getFullYear(),
        hoje.getMonth() + offset,
        1,
        0,
        0,
        0
      );

    const fim =
      new Date(
        inicio.getFullYear(),
        inicio.getMonth() + 1,
        1,
        0,
        0,
        0
      );

    const total =
      gastosVariaveis
        .filter(item => {
          return (
            item.data.getTime() >=
              inicio.getTime() &&
            item.data.getTime() <
              fim.getTime()
          );
        })
        .reduce(
          (sum, item) =>
            sum + item.valor,
          0
        );

    if (total > 0) {
      totaisHistoricos.push(
        arredondarDinheiro_(
          total
        )
      );
    }
  }

  const mediaHistorica =
    totaisHistoricos.length
      ? arredondarDinheiro_(
          totaisHistoricos.reduce(
            (sum, valor) =>
              sum + valor,
            0
          ) /
          totaisHistoricos.length
        )
      : 0;

  let projetadoAtual = 0;

  if (
    mediaHistorica > 0 &&
    ritmoProjetado > 0
  ) {
    let pesoRitmo = 0.3;

    if (diasDecorridos >= 15) {
      pesoRitmo = 0.7;
    } else if (
      diasDecorridos >= 7
    ) {
      pesoRitmo = 0.5;
    }

    projetadoAtual =
      arredondarDinheiro_(
        ritmoProjetado *
          pesoRitmo +
        mediaHistorica *
          (1 - pesoRitmo)
      );
  } else {
    projetadoAtual =
      Math.max(
        ritmoProjetado,
        mediaHistorica,
        atualAteHoje
      );
  }

  projetadoAtual =
    Math.max(
      projetadoAtual,
      atualAteHoje
    );

  let projetadoMesFuturo = 0;

  if (
    totaisHistoricos.length >= 2
  ) {
    projetadoMesFuturo =
      mediaHistorica;
  } else if (
    mediaHistorica > 0 &&
    ritmoProjetado > 0
  ) {
    projetadoMesFuturo =
      arredondarDinheiro_(
        (
          mediaHistorica +
          ritmoProjetado
        ) / 2
      );
  } else {
    projetadoMesFuturo =
      Math.max(
        mediaHistorica,
        ritmoProjetado
      );
  }

  let confianca =
    'Baixa';

  if (
    totaisHistoricos.length >= 3
  ) {
    confianca =
      'Alta';
  } else if (
    totaisHistoricos.length >= 1
  ) {
    confianca =
      'Media';
  } else if (
    diasDecorridos >= 15
  ) {
    confianca =
      'Media';
  }

  return {
    atualAteHoje:
      atualAteHoje,
    ritmoProjetado:
      ritmoProjetado,
    mediaHistorica:
      mediaHistorica,
    mesesHistoricos:
      totaisHistoricos.length,
    projetadoAtual:
      arredondarDinheiro_(
        projetadoAtual
      ),
    projetadoMesFuturo:
      arredondarDinheiro_(
        projetadoMesFuturo
      ),
    confianca:
      confianca
  };
}

function projetarRecorrenciasForecast_(meses) {
  const ss =
    getFinanceSpreadsheet_();

  const recSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.RECURRENCES
    );

  if (
    !recSheet ||
    recSheet.getLastRow() < 2
  ) {
    return;
  }

  const context =
    getFinanceContext_();

  const hoje =
    new Date();

  const hojeInicio =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      hoje.getDate(),
      0,
      0,
      0
    );

  const limite =
    meses[
      meses.length - 1
    ].fim;

  const rows =
    recSheet
      .getRange(
        2,
        1,
        recSheet.getLastRow() - 1,
        15
      )
      .getValues();

  rows.forEach(row => {
    const ativa =
      normalizarTexto_(
        row[11]
      );

    if (ativa === 'nao') {
      return;
    }

    const tipo =
      String(row[2] || '');

    const valor =
      Number(row[4] || 0);

    const meio =
      String(row[6] || '');

    const cartao =
      String(row[7] || '');

    const dia =
      Number(row[8] || 0);

    const inicio =
      row[9] instanceof Date
        ? row[9]
        : null;

    const fim =
      row[10] instanceof Date
        ? row[10]
        : null;

    const ultimaGeracao =
      row[12] instanceof Date
        ? row[12]
        : null;

    if (
      !inicio ||
      !Number.isFinite(valor) ||
      valor <= 0 ||
      !Number.isInteger(dia) ||
      dia < 1 ||
      dia > 31
    ) {
      return;
    }

    let proxima =
      ultimaGeracao
        ? calcularProximaOcorrenciaMensal_(
            ultimaGeracao,
            dia
          )
        : calcularPrimeiraOcorrenciaMensal_(
            inicio,
            dia
          );

    while (
      proxima.getTime() <=
      hojeInicio.getTime()
    ) {
      proxima =
        calcularProximaOcorrenciaMensal_(
          proxima,
          dia
        );
    }

    while (
      proxima.getTime() <
      limite.getTime()
    ) {
      if (
        fim &&
        proxima.getTime() >
          fim.getTime()
      ) {
        break;
      }

      if (tipo === 'Receita') {
        const mes =
          localizarMesForecast_(
            meses,
            proxima
          );

        if (mes) {
          mes.recorrenciasReceita +=
            valor;
        }
      } else if (
        tipo === 'Despesa'
      ) {
        const mesConsumo =
          localizarMesForecast_(
            meses,
            proxima
          );

        if (mesConsumo) {
          mesConsumo.recorrenciasDespesa +=
            valor;
        }

        if (meio === 'Credito') {
          const card =
            (context.cards || [])
              .find(item => {
                const ref =
                  normalizarTexto_(
                    cartao
                  );

                return (
                  normalizarTexto_(
                    item.nome
                  ) === ref ||
                  normalizarTexto_(
                    item.instituicao
                  ) === ref
                );
              });

          if (card) {
            const vencimento =
              calcularPrimeiroVencimento_(
                proxima,
                card
              );

            const mesFatura =
              localizarMesForecast_(
                meses,
                vencimento
              );

            if (mesFatura) {
              mesFatura.recorrenciasCreditoFatura +=
                valor;
            }
          }
        } else {
          const mesCaixa =
            localizarMesForecast_(
              meses,
              proxima
            );

          if (mesCaixa) {
            mesCaixa.recorrenciasImediatas +=
              valor;
          }
        }
      }

      proxima =
        calcularProximaOcorrenciaMensal_(
          proxima,
          dia
        );
    }
  });
}

function calcularForecastFinanceiro_() {
  const ss =
    getFinanceSpreadsheet_();

  const meses =
    gerarMesesForecast_(3);

  const hoje =
    new Date();

  const hojeFim =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      hoje.getDate(),
      23,
      59,
      59
    );

  const perfilVariavel =
    calcularPerfilVariavel_();

  const saldoAtual =
    obterSaldoTotalContas_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (
    txSheet &&
    txSheet.getLastRow() >= 2
  ) {
    const rows =
      txSheet
        .getRange(
          2,
          1,
          txSheet.getLastRow() - 1,
          16
        )
        .getValues();

    rows.forEach(row => {
      const data =
        row[1] instanceof Date
          ? row[1]
          : null;

      const tipo =
        String(row[2] || '');

      const valor =
        Number(row[5] || 0);

      const meio =
        String(row[7] || '');

      if (
        !data ||
        !Number.isFinite(valor) ||
        valor <= 0
      ) {
        return;
      }

      const mes =
        localizarMesForecast_(
          meses,
          data
        );

      if (!mes) {
        return;
      }

      if (tipo === 'Receita') {
        mes.receitasConhecidas +=
          valor;
      } else if (
        tipo === 'Despesa'
      ) {
        mes.despesasConhecidas +=
          valor;

        if (
          meio !== 'Credito' &&
          data.getTime() >
            hojeFim.getTime()
        ) {
          mes.despesasImediatasFuturas +=
            valor;
        }
      }
    });
  }

  const invoiceSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.INVOICES
    );

  if (
    invoiceSheet &&
    invoiceSheet.getLastRow() >= 2
  ) {
    const rows =
      invoiceSheet
        .getRange(
          2,
          1,
          invoiceSheet.getLastRow() - 1,
          9
        )
        .getValues();

    rows.forEach(row => {
      const vencimento =
        row[2] instanceof Date
          ? row[2]
          : null;

      const saldo =
        Number(row[5] || 0);

      if (
        !vencimento ||
        !Number.isFinite(saldo) ||
        saldo <= 0
      ) {
        return;
      }

      const mes =
        localizarMesForecast_(
          meses,
          vencimento
        );

      if (mes) {
        mes.faturasConhecidas +=
          saldo;
      }
    });
  }

  projetarRecorrenciasForecast_(
    meses
  );

  const primeiroMes =
    meses[0];

  primeiroMes.variavelAdicional =
    arredondarDinheiro_(
      Math.max(
        0,
        perfilVariavel.projetadoAtual -
        perfilVariavel.atualAteHoje
      )
    );

  for (
    let i = 1;
    i < meses.length;
    i++
  ) {
    meses[i].variavelAdicional =
      perfilVariavel.projetadoMesFuturo;
  }

  let saldoCorrente =
    saldoAtual;

  meses.forEach((mes, index) => {
    mes.receitasConhecidas =
      arredondarDinheiro_(
        mes.receitasConhecidas
      );

    mes.despesasConhecidas =
      arredondarDinheiro_(
        mes.despesasConhecidas
      );

    mes.recorrenciasReceita =
      arredondarDinheiro_(
        mes.recorrenciasReceita
      );

    mes.recorrenciasDespesa =
      arredondarDinheiro_(
        mes.recorrenciasDespesa
      );

    mes.recorrenciasImediatas =
      arredondarDinheiro_(
        mes.recorrenciasImediatas
      );

    mes.recorrenciasCreditoFatura =
      arredondarDinheiro_(
        mes.recorrenciasCreditoFatura
      );

    mes.faturasConhecidas =
      arredondarDinheiro_(
        mes.faturasConhecidas
      );

    mes.faturasPrevistas =
      arredondarDinheiro_(
        mes.faturasConhecidas +
        mes.recorrenciasCreditoFatura
      );

    const receitasPrevistas =
      arredondarDinheiro_(
        mes.receitasConhecidas +
        mes.recorrenciasReceita
      );

    const recorrenciasFuturas =
      arredondarDinheiro_(
        mes.recorrenciasDespesa
      );

    mes.despesaTotalEstimada =
      arredondarDinheiro_(
        mes.despesasConhecidas +
        recorrenciasFuturas +
        mes.variavelAdicional
      );

    mes.resultadoEstimado =
      arredondarDinheiro_(
        receitasPrevistas -
        mes.despesaTotalEstimada
      );

    let entradasCaixa =
      mes.recorrenciasReceita;

    let saidasImediatas =
      mes.recorrenciasImediatas;

    if (index === 0) {
      const txSheetAtual =
        ss.getSheetByName(
          FINANCE_AI.SHEETS.TRANSACTIONS
        );

      if (
        txSheetAtual &&
        txSheetAtual.getLastRow() >= 2
      ) {
        const rows =
          txSheetAtual
            .getRange(
              2,
              1,
              txSheetAtual.getLastRow() - 1,
              16
            )
            .getValues();

        rows.forEach(row => {
          const data =
            row[1] instanceof Date
              ? row[1]
              : null;

          const tipo =
            String(row[2] || '');

          const valor =
            Number(row[5] || 0);

          const meio =
            String(row[7] || '');

          if (
            !data ||
            !Number.isFinite(valor) ||
            valor <= 0 ||
            data.getTime() <=
              hojeFim.getTime() ||
            chaveMes_(data) !==
              mes.competencia
          ) {
            return;
          }

          if (tipo === 'Receita') {
            entradasCaixa +=
              valor;
          } else if (
            tipo === 'Despesa' &&
            meio !== 'Credito'
          ) {
            saidasImediatas +=
              valor;
          }
        });
      }
    } else {
      entradasCaixa +=
        mes.receitasConhecidas;

      const txSheetFuturo =
        ss.getSheetByName(
          FINANCE_AI.SHEETS.TRANSACTIONS
        );

      if (
        txSheetFuturo &&
        txSheetFuturo.getLastRow() >= 2
      ) {
        const rows =
          txSheetFuturo
            .getRange(
              2,
              1,
              txSheetFuturo.getLastRow() - 1,
              16
            )
            .getValues();

        rows.forEach(row => {
          const data =
            row[1] instanceof Date
              ? row[1]
              : null;

          const tipo =
            String(row[2] || '');

          const valor =
            Number(row[5] || 0);

          const meio =
            String(row[7] || '');

          if (
            !data ||
            !Number.isFinite(valor) ||
            valor <= 0 ||
            chaveMes_(data) !==
              mes.competencia
          ) {
            return;
          }

          if (
            tipo === 'Despesa' &&
            meio !== 'Credito'
          ) {
            saidasImediatas +=
              valor;
          }
        });
      }
    }

    saldoCorrente =
      arredondarDinheiro_(
        saldoCorrente +
        entradasCaixa -
        saidasImediatas -
        mes.faturasPrevistas
      );

    mes.saldoCompromissos =
      saldoCorrente;

    mes.receitasPrevistas =
      receitasPrevistas;

    mes.recorrenciasFuturas =
      recorrenciasFuturas;

    mes.confianca =
      perfilVariavel.confianca;
  });

  return {
    meses: meses,
    saldoAtual:
      saldoAtual,
    mediaVariavelHistorica:
      perfilVariavel.mediaHistorica,
    ritmoVariavelProjetado:
      perfilVariavel.ritmoProjetado,
    mesesHistoricos:
      perfilVariavel.mesesHistoricos,
    confianca:
      perfilVariavel.confianca,
    resumoParaIA: {
      confianca:
        perfilVariavel.confianca,
      mediaVariavelHistorica:
        perfilVariavel.mediaHistorica,
      ritmoVariavelProjetadoMesAtual:
        perfilVariavel.ritmoProjetado,
      saldoAtual:
        saldoAtual,
      meses:
        meses.map(mes => ({
          competencia:
            mes.competencia,
          receitasPrevistas:
            mes.receitasPrevistas,
          despesasConhecidas:
            mes.despesasConhecidas,
          recorrenciasFuturas:
            mes.recorrenciasFuturas,
          variavelAdicionalEstimado:
            mes.variavelAdicional,
          despesaTotalEstimada:
            mes.despesaTotalEstimada,
          resultadoEstimado:
            mes.resultadoEstimado,
          faturasPrevistas:
            mes.faturasPrevistas,
          saldoAposCompromissosConhecidos:
            mes.saldoCompromissos
        }))
    }
  };
}

function atualizarPrevisoes_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.FORECASTS
    );

  configurarPrevisoes_(
    sheet
  );

  const forecast =
    calcularForecastFinanceiro_();

  sheet
    .getRange('B5')
    .setValue(
      forecast.mediaVariavelHistorica
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange('B6')
    .setValue(
      forecast.ritmoVariavelProjetado
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange('B7')
    .setValue(
      forecast.mesesHistoricos
    );

  sheet
    .getRange('B8')
    .setValue(
      forecast.confianca
    );

  sheet
    .getRange('B9')
    .setValue(
      forecast.saldoAtual
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  const rows =
    forecast.meses
      .map(mes => [
        mes.competencia,
        mes.receitasPrevistas,
        mes.despesasConhecidas,
        mes.recorrenciasFuturas,
        mes.variavelAdicional,
        mes.despesaTotalEstimada,
        mes.resultadoEstimado,
        mes.faturasPrevistas,
        mes.saldoCompromissos,
        mes.confianca
      ]);

  if (rows.length) {
    sheet
      .getRange(
        13,
        1,
        rows.length,
        10
      )
      .setValues(rows);

    sheet
      .getRange(
        13,
        2,
        rows.length,
        8
      )
      .setNumberFormat(
        'R$ #,##0.00'
      );
  }
}

function obterHistoricoConversacional_(limite) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.AI_CONVERSATIONS
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return [];
  }

  const quantidade =
    Math.min(
      Number(limite || 6),
      sheet.getLastRow() - 1
    );

  const startRow =
    sheet.getLastRow() -
    quantidade +
    1;

  return sheet
    .getRange(
      startRow,
      2,
      quantidade,
      4
    )
    .getValues()
    .map(row => ({
      data:
        row[0] instanceof Date
          ? Utilities.formatDate(
              row[0],
              FINANCE_AI.TIMEZONE,
              'yyyy-MM-dd HH:mm'
            )
          : '',
      pergunta:
        String(row[1] || ''),
      resposta:
        String(row[2] || ''),
      tipo:
        String(row[3] || '')
    }));
}

function registrarConversaIA_(pergunta, resposta, tipo) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.AI_CONVERSATIONS
    );

  configurarConversasIA_(sheet);

  sheet.appendRow([
    Utilities.getUuid(),
    new Date(),
    safeText_(pergunta),
    safeText_(resposta),
    safeText_(tipo || 'ConsultaLivre'),
    FINANCE_AI.MODEL
  ]);

  const row =
    sheet.getLastRow();

  sheet
    .getRange(row, 2)
    .setNumberFormat(
      'dd/MM/yyyy HH:mm'
    );

  sheet
    .getRange(row, 3, 1, 2)
    .setWrap(true);
}

function obterOrcamentosSnapshot_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.BUDGET_SUMMARY
    );

  if (
    !sheet ||
    sheet.getLastRow() < 6
  ) {
    return [];
  }

  return sheet
    .getRange(
      6,
      1,
      sheet.getLastRow() - 5,
      6
    )
    .getValues()
    .filter(row =>
      String(row[0] || '').trim()
    )
    .map(row => ({
      categoria:
        String(row[0] || ''),
      orcamento:
        Number(row[1] || 0),
      gasto:
        Number(row[2] || 0),
      restante:
        Number(row[3] || 0),
      usoPercentual:
        Number(row[4] || 0) * 100,
      status:
        String(row[5] || '')
    }));
}

function obterSaldosSnapshot_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.BALANCES
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return [];
  }

  return sheet
    .getRange(
      2,
      1,
      sheet.getLastRow() - 1,
      9
    )
    .getValues()
    .filter(row =>
      String(row[0] || '').trim()
    )
    .map(row => ({
      conta:
        String(row[0] || ''),
      saldoInicial:
        Number(row[1] || 0),
      receitas:
        Number(row[2] || 0),
      despesasImediatas:
        Number(row[3] || 0),
      pagamentosFatura:
        Number(row[4] || 0),
      transferenciasRecebidas:
        Number(row[5] || 0),
      transferenciasEnviadas:
        Number(row[6] || 0),
      saldoCalculado:
        Number(row[7] || 0)
    }));
}


function normalizarCompetenciaFaturaRC3F32_(
  valor
) {
  if (
    valor instanceof Date &&
    !isNaN(
      valor.getTime()
    )
  ) {
    return Utilities
      .formatDate(
        valor,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      );
  }

  const texto =
    String(
      valor ||
      ''
    ).trim();

  const direto =
    texto.match(
      /^(20\d{2})-(0[1-9]|1[0-2])$/
    );

  if (
    direto
  ) {
    return (
      direto[1] +
      '-' +
      direto[2]
    );
  }

  const br =
    texto.match(
      /^(0?[1-9]|1[0-2])[\/-](20\d{2})$/
    );

  if (
    br
  ) {
    return (
      br[2] +
      '-' +
      String(
        Number(
          br[1]
        )
      ).padStart(
        2,
        '0'
      )
    );
  }

  return texto;
}

function obterFaturasSnapshot_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.INVOICES
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return [];
  }

  return sheet
    .getRange(
      2,
      1,
      sheet.getLastRow() - 1,
      9
    )
    .getValues()
    .filter(row =>
      String(row[0] || '').trim()
    )
    .map(row => ({
      cartao:
        String(row[0] || ''),
      competencia:
        normalizarCompetenciaFaturaRC3F32_(
          row[1]
        ),
      vencimento:
        row[2] instanceof Date
          ? Utilities.formatDate(
              row[2],
              FINANCE_AI.TIMEZONE,
              'yyyy-MM-dd'
            )
          : '',
      previsto:
        Number(row[3] || 0),
      pago:
        Number(row[4] || 0),
      saldo:
        Number(row[5] || 0),
      status:
        String(row[6] || ''),
      lancamentos:
        Number(row[7] || 0),
      ultimoPagamento:
        row[8] instanceof Date
          ? Utilities.formatDate(
              row[8],
              FINANCE_AI.TIMEZONE,
              'yyyy-MM-dd'
            )
          : ''
    }));
}

function obterTransacoesRecentesSnapshot_(dias, limite) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return [];
  }

  const hoje =
    new Date();

  const inicio =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      hoje.getDate() -
        Number(dias || 60),
      0,
      0,
      0
    );

  const rows =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        16
      )
      .getValues();

  return rows
    .filter(row => {
      return (
        row[1] instanceof Date &&
        row[1].getTime() >=
          inicio.getTime()
      );
    })
    .sort((a, b) =>
      b[1].getTime() -
      a[1].getTime()
    )
    .slice(
      0,
      Number(limite || 80)
    )
    .map(row => ({
      data:
        Utilities.formatDate(
          row[1],
          FINANCE_AI.TIMEZONE,
          'yyyy-MM-dd'
        ),
      tipo:
        String(row[2] || ''),
      descricao:
        String(row[3] || ''),
      categoria:
        String(row[4] || ''),
      valor:
        Number(row[5] || 0),
      conta:
        String(row[6] || ''),
      meioPagamento:
        String(row[7] || ''),
      cartao:
        String(row[8] || ''),
      parcela:
        String(row[13] || '')
    }));
}

function obterRelatoriosRecentesSnapshot_(limite) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.REPORTS
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return [];
  }

  const quantidade =
    Math.min(
      Number(limite || 5),
      sheet.getLastRow() - 1
    );

  const startRow =
    sheet.getLastRow() -
    quantidade +
    1;

  return sheet
    .getRange(
      startRow,
      2,
      quantidade,
      5
    )
    .getValues()
    .map(row => ({
      geradoEm:
        row[0] instanceof Date
          ? Utilities.formatDate(
              row[0],
              FINANCE_AI.TIMEZONE,
              'yyyy-MM-dd HH:mm'
            )
          : '',
      tipo:
        String(row[1] || ''),
      periodo:
        String(row[2] || ''),
      titulo:
        String(row[3] || ''),
      conteudo:
        String(row[4] || '')
    }));
}

function montarSnapshotInteligente_() {
  const financeContext =
    getFinanceContext_();

  const analise =
    calcularContextoAnalitico_();

  const padroes =
    calcularPadroesFinanceiros_();

  const forecast =
    calcularForecastFinanceiro_();

  const assinaturas =
    lerAssinaturas_()
      .map(item => ({
        servico:
          item.servico,
        categoria:
          item.categoria,
        valor:
          item.valor,
        frequencia:
          item.frequencia,
        dia:
          item.dia,
        cartao:
          item.cartao,
        status:
          item.status,
        proxima:
          item.proxima instanceof Date
            ? Utilities.formatDate(
                item.proxima,
                FINANCE_AI.TIMEZONE,
                'yyyy-MM-dd'
              )
            : ''
      }));

  const metas =
    lerMetas_()
      .map(meta => ({
        nome:
          meta.nome,
        valorAlvo:
          meta.valorAlvo,
        acumulado:
          meta.acumulado,
        restante:
          Math.max(
            0,
            arredondarDinheiro_(
              meta.valorAlvo -
              meta.acumulado
            )
          ),
        dataAlvo:
          meta.dataAlvo instanceof Date
            ? Utilities.formatDate(
                meta.dataAlvo,
                FINANCE_AI.TIMEZONE,
                'yyyy-MM-dd'
              )
            : '',
        status:
          meta.status
      }));

  return {
    geradoEm:
      Utilities.formatDate(
        new Date(),
        FINANCE_AI.TIMEZONE,
        'yyyy-MM-dd HH:mm:ss'
      ),
    resumoMensal:
      analise.resumoParaIA,
    analiseCompleta: {
      receitas:
        analise.receitas,
      despesas:
        analise.despesas,
      despesasAteHoje:
        analise.despesasAteHoje,
      despesasFuturasMes:
        analise.despesasFuturasMes,
      resultado:
        analise.resultado,
      taxaPoupancaPercentual:
        analise.taxaPoupanca * 100,
      saldoContas:
        analise.saldoContas,
      faturasAbertas:
        analise.faturasAbertas,
      assinaturasMensais:
        analise.assinaturasMensais,
      maiorCategoria:
        analise.maiorCategoria,
      rankingCategorias:
        analise.rankingCategorias,
      situacao:
        analise.situacao
    },
    padroes:
      padroes.resumoParaIA,
    forecast:
      forecast.resumoParaIA,
    contas:
      (
        financeContext.accountDetails ||
        []
      ).map(
        item => ({
          nome:
            item.nome,
          tipo:
            item.tipo,
          instituicao:
            item.instituicao
        })
      ),
    saldos:
      obterSaldosSnapshot_(),
    faturas:
      obterFaturasSnapshot_(),
    orcamentos:
      obterOrcamentosSnapshot_(),
    assinaturas:
      assinaturas,
    metas:
      metas,
    transacoesRecentes:
      obterTransacoesRecentesSnapshot_(
        60,
        80
      )
  };
}

function chamarGeminiTexto_(systemText, userText, maxTokens) {
  const apiKey =
    getApiKey_();

  const url =
    'https://generativelanguage.googleapis.com/v1beta/models/' +
    encodeURIComponent(
      FINANCE_AI.MODEL
    ) +
    ':generateContent';

  const payload = {
    systemInstruction: {
      parts: [
        {
          text:
            String(systemText || '')
        }
      ]
    },
    contents: [
      {
        parts: [
          {
            text:
              String(userText || '')
          }
        ]
      }
    ],
    generationConfig: {
      temperature: 0.2,
      maxOutputTokens:
        Number(maxTokens || 1800)
    }
  };

  const response =
    UrlFetchApp.fetch(
      url,
      {
        method: 'post',
        contentType:
          'application/json',
        headers: {
          'x-goog-api-key':
            apiKey
        },
        payload:
          JSON.stringify(
            payload
          ),
        muteHttpExceptions:
          true
      }
    );

  const status =
    response.getResponseCode();

  if (
    status < 200 ||
    status >= 300
  ) {
    throw new Error(
      'Gemini API HTTP ' +
      status +
      ': ' +
      response.getContentText()
    );
  }

  const data =
    JSON.parse(
      response.getContentText()
    );

  const parts =
    (
      (
        (
          data.candidates ||
          []
        )[0] ||
        {}
      ).content ||
      {}
    ).parts ||
    [];

  return parts
    .map(part =>
      part.text || ''
    )
    .join('')
    .trim();
}



// ===================================================================
// FINANCE AI LITE v1.2 - FASE 5.3
// Consultas conversacionais avancadas
// Gemini interpreta; motores 5.1/5.2 calculam; Gemini explica.
// ===================================================================

function textoOpcionalBuscaV53_(
  value
) {
  const text =
    String(
      value || ''
    ).trim();

  const normalized =
    normalizarTexto_(
      text
    );

  return (
    !text ||
    normalized ===
      'nao informado'
  )
    ? ''
    : text;
}

function numeroFinanceiroOpcionalBuscaV53_(
  value
) {
  const number =
    numeroOpcionalBuscaV53_(
      value
    );

  // Valores financeiros do ledger são positivos.
  // Alguns retornos estruturados do Gemini preenchem campos
  // numéricos opcionais irrelevantes com 0. Nesses filtros,
  // zero significa "não informado", não um limite real.
  return (
    number === null ||
    number <= 0
  )
    ? null
    : number;
}

function numeroOpcionalBuscaV53_(
  value
) {
  if (
    value === '' ||
    value === null ||
    value === undefined
  ) {
    return null;
  }

  const number =
    Number(
      value
    );

  return Number.isFinite(
    number
  )
    ? number
    : null;
}

function periodoOpcionalBuscaV53_(
  value,
  fallback
) {
  const text =
    textoOpcionalBuscaV53_(
      value
    );

  return text ||
    fallback ||
    'Tudo';
}

function montarConsultaBaseV53_(
  tx
) {
  const query = {
    periodo:
      periodoOpcionalBuscaV53_(
        tx.buscaPeriodo,
        'Tudo'
      ),
    campoData:
      periodoOpcionalBuscaV53_(
        tx.buscaCampoData,
        'Financeira'
      ),
    descricao:
      textoOpcionalBuscaV53_(
        tx.buscaDescricao
      ),
    textoLivre:
      textoOpcionalBuscaV53_(
        tx.buscaTextoLivre
      ),
    categoria:
      textoOpcionalBuscaV53_(
        tx.buscaCategoria
      ),
    conta:
      textoOpcionalBuscaV53_(
        tx.buscaConta
      ),
    cartao:
      textoOpcionalBuscaV53_(
        tx.buscaCartao
      ),
    tipo:
      textoOpcionalBuscaV53_(
        tx.buscaTipo
      ),
    meioPagamento:
      textoOpcionalBuscaV53_(
        tx.buscaMeioPagamento
      ),
    grupoParcelamento:
      textoOpcionalBuscaV53_(
        tx.buscaGrupoParcelamento
      ),
    somenteParceladas:
      tx.buscaSomenteParceladas ===
        true
  };

  const quantidade =
    numeroOpcionalBuscaV53_(
      tx.buscaQuantidadePeriodo
    );

  const valor =
    numeroFinanceiroOpcionalBuscaV53_(
      tx.buscaValor
    );

  const valorMin =
    numeroFinanceiroOpcionalBuscaV53_(
      tx.buscaValorMin
    );

  const valorMax =
    numeroFinanceiroOpcionalBuscaV53_(
      tx.buscaValorMax
    );

  const limite =
    numeroOpcionalBuscaV53_(
      tx.buscaLimite
    );

  if (
    quantidade !==
      null &&
    quantidade > 0
  ) {
    query.quantidadePeriodo =
      quantidade;
  }

  if (
    textoOpcionalBuscaV53_(
      tx.buscaDataInicio
    )
  ) {
    query.dataInicio =
      textoOpcionalBuscaV53_(
        tx.buscaDataInicio
      );
  }

  if (
    textoOpcionalBuscaV53_(
      tx.buscaDataFim
    )
  ) {
    query.dataFim =
      textoOpcionalBuscaV53_(
        tx.buscaDataFim
      );
  }

  if (
    valor !==
      null
  ) {
    query.valor =
      valor;
  }

  if (
    valorMin !==
      null
  ) {
    query.valorMin =
      valorMin;
  }

  if (
    valorMax !==
      null
  ) {
    query.valorMax =
      valorMax;
  }

  const order =
    textoOpcionalBuscaV53_(
      tx.buscaOrdem
    );

  if (order) {
    query.ordem =
      order;
  }

  if (
    limite !==
      null &&
    limite > 0
  ) {
    query.limite =
      limite;
  }

  return query;
}

function montarPeriodoComparacaoV53_(
  tx,
  lado
) {
  const anterior =
    lado ===
      'Anterior';

  const periodo =
    periodoOpcionalBuscaV53_(
      anterior
        ? tx.comparacaoPeriodoAnterior
        : tx.comparacaoPeriodoAtual,
      ''
    );

  const quantidade =
    numeroOpcionalBuscaV53_(
      anterior
        ? tx.comparacaoQuantidadeAnterior
        : tx.comparacaoQuantidadeAtual
    );

  const dataInicio =
    textoOpcionalBuscaV53_(
      anterior
        ? tx.comparacaoDataInicioAnterior
        : tx.comparacaoDataInicioAtual
    );

  const dataFim =
    textoOpcionalBuscaV53_(
      anterior
        ? tx.comparacaoDataFimAnterior
        : tx.comparacaoDataFimAtual
    );

  const spec = {
    periodo:
      periodo
  };

  if (
    quantidade !==
      null &&
    quantidade > 0
  ) {
    spec.quantidadePeriodo =
      quantidade;
  }

  if (dataInicio) {
    spec.dataInicio =
      dataInicio;
  }

  if (dataFim) {
    spec.dataFim =
      dataFim;
  }

  return spec;
}

function topNV53_(
  tx,
  fallback
) {
  const n =
    numeroOpcionalBuscaV53_(
      tx.buscaTopN
    );

  return n ===
    null ||
  n <= 0
    ? (
        fallback ||
        10
      )
    : n;
}

function metricaV53_(
  tx,
  field,
  fallback
) {
  const value =
    textoOpcionalBuscaV53_(
      tx[field]
    );

  return value ||
    fallback;
}

function validarConsultaAvancadaV53_(
  tx,
  referencia
) {
  const tipo =
    String(
      tx &&
      tx.consultaAvancada ||
      ''
    );

  const allowed = [
    'Busca',
    'RankingAgrupado',
    'MaioresLancamentos',
    'CompararPeriodos',
    'CrescimentoCategorias'
  ];

  if (
    !allowed.includes(
      tipo
    )
  ) {
    return {
      ok: false,
      erro:
        'Tipo de consulta avancada invalido.'
    };
  }

  const query =
    montarConsultaBaseV53_(
      tx
    );

  const normalized =
    normalizarConsultaBuscaV51_(
      query,
      referencia ||
        new Date()
    );

  if (!normalized.ok) {
    return {
      ok: false,
      erro:
        normalized.erro
    };
  }

  const topN =
    topNV53_(
      tx,
      tipo ===
        'MaioresLancamentos'
        ? 1
        : 10
    );

  if (
    !Number.isInteger(
      topN
    ) ||
    topN < 1 ||
    topN > 100
  ) {
    return {
      ok: false,
      erro:
        'Top N deve ser inteiro entre 1 e 100.'
    };
  }

  if (
    tipo ===
      'RankingAgrupado'
  ) {
    const group =
      textoOpcionalBuscaV53_(
        tx.buscaAgruparPor
      );

    if (!group) {
      return {
        ok: false,
        erro:
          'Informe o agrupamento do ranking.'
      };
    }
  }

  if (
    tipo ===
      'CompararPeriodos' ||
    tipo ===
      'CrescimentoCategorias'
  ) {
    const anterior =
      montarPeriodoComparacaoV53_(
        tx,
        'Anterior'
      );

    const atual =
      montarPeriodoComparacaoV53_(
        tx,
        'Atual'
      );

    if (
      !textoOpcionalBuscaV53_(
        tx.comparacaoPeriodoAnterior
      ) ||
      !textoOpcionalBuscaV53_(
        tx.comparacaoPeriodoAtual
      )
    ) {
      return {
        ok: false,
        erro:
          'Informe os dois periodos da comparacao.'
      };
    }

    const validationBefore =
      periodoBuscaV51_(
        anterior.periodo,
        referencia ||
          new Date(),
        anterior.quantidadePeriodo,
        anterior.dataInicio,
        anterior.dataFim
      );

    const validationCurrent =
      periodoBuscaV51_(
        atual.periodo,
        referencia ||
          new Date(),
        atual.quantidadePeriodo,
        atual.dataInicio,
        atual.dataFim
      );

    if (
      !validationBefore.ok ||
      !validationCurrent.ok
    ) {
      return {
        ok: false,
        erro:
          !validationBefore.ok
            ? validationBefore.erro
            : validationCurrent.erro
      };
    }
  }

  return {
    ok: true
  };
}

function executarConsultaAvancadaV53_(
  tx,
  referencia
) {
  const validacao =
    validarConsultaAvancadaV53_(
      tx,
      referencia ||
        new Date()
    );

  if (!validacao.ok) {
    return {
      ok: false,
      erro:
        validacao.erro
    };
  }

  const tipo =
    tx.consultaAvancada;

  const query =
    montarConsultaBaseV53_(
      tx
    );

  const ref =
    referencia ||
    new Date();

  if (
    tipo ===
      'Busca'
  ) {
    return {
      ok: true,
      tipo:
        tipo,
      dados:
        buscarFinanceiroAvancadoV51_(
          query,
          ref
        )
    };
  }

  if (
    tipo ===
      'RankingAgrupado'
  ) {
    return {
      ok: true,
      tipo:
        tipo,
      dados:
        rankingAgrupadoFinanceiroV52_(
          query,
          textoOpcionalBuscaV53_(
            tx.buscaAgruparPor
          ) ||
          'Categoria',
          {
            metrica:
              metricaV53_(
                tx,
                'buscaMetrica',
                normalizarTexto_(
                  query.tipo
                ) ===
                  'despesa'
                  ? 'despesas'
                  : 'valorTotal'
              ),
            direcao:
              textoOpcionalBuscaV53_(
                tx.buscaDirecao
              ) ||
              'DESC',
            topN:
              topNV53_(
                tx,
                10
              )
          },
          ref
        )
    };
  }

  if (
    tipo ===
      'MaioresLancamentos'
  ) {
    return {
      ok: true,
      tipo:
        tipo,
      dados:
        rankingMaioresLancamentosV52_(
          query,
          topNV53_(
            tx,
            1
          ),
          ref
        )
    };
  }

  const anterior =
    montarPeriodoComparacaoV53_(
      tx,
      'Anterior'
    );

  const atual =
    montarPeriodoComparacaoV53_(
      tx,
      'Atual'
    );

  if (
    tipo ===
      'CompararPeriodos'
  ) {
    const group =
      textoOpcionalBuscaV53_(
        tx.buscaAgruparPor
      );

    return {
      ok: true,
      tipo:
        tipo,
      dados:
        compararPeriodosFinanceirosV52_(
          query,
          anterior,
          atual,
          group
            ? {
                agruparPor:
                  group,
                metricaGrupo:
                  metricaV53_(
                    tx,
                    'buscaMetricaGrupo',
                    normalizarTexto_(
                      query.tipo
                    ) ===
                      'despesa'
                      ? 'despesas'
                      : (
                          normalizarTexto_(
                            query.tipo
                          ) ===
                            'receita'
                            ? 'receitas'
                            : 'valorTotal'
                        )
                  )
              }
            : {},
          ref
        )
    };
  }

  return {
    ok: true,
    tipo:
      tipo,
    dados:
      categoriasQueMaisCresceramV52_(
        query,
        anterior,
        atual,
        topNV53_(
          tx,
          10
        ),
        ref
      )
  };
}

function cortarPayloadConsultaV53_(
  result
) {
  const copy =
    JSON.parse(
      JSON.stringify(
        result || {}
      )
    );

  if (
    copy &&
    copy.dados &&
    Array.isArray(
      copy.dados.resultados
    )
  ) {
    copy.dados.resultados =
      copy.dados.resultados.slice(
        0,
        20
      );
  }

  if (
    copy &&
    copy.dados &&
    Array.isArray(
      copy.dados.ranking
    )
  ) {
    copy.dados.ranking =
      copy.dados.ranking.slice(
        0,
        20
      );
  }

  if (
    copy &&
    copy.dados &&
    Array.isArray(
      copy.dados.grupos
    )
  ) {
    copy.dados.grupos =
      copy.dados.grupos.slice(
        0,
        20
      );
  }

  return copy;
}

function formatarPercentualV53_(
  value
) {
  return value ===
    null ||
  value ===
    undefined
    ? 'sem base comparavel'
    : formatarPercentualInsightV31_(
        value
      );
}

function fallbackConsultaAvancadaV53_(
  result
) {
  if (
    !result ||
    !result.ok ||
    !result.dados ||
    result.dados.ok ===
      false
  ) {
    return (
      'Nao foi possivel executar a consulta financeira: ' +
      String(
        result &&
        result.dados &&
        result.dados.erro ||
        result &&
        result.erro ||
        'consulta invalida'
      )
    );
  }

  const data =
    result.dados;

  if (
    result.tipo ===
      'Busca'
  ) {
    const resumo =
      data.resumo || {};

    const lines = [
      'Encontrei ' +
        Number(
          data.totalSemLimite ||
          data.total ||
          0
        ) +
        ' lancamento(s) no criterio informado.',
      'Despesas: ' +
        formatarDinheiroInsightV31_(
          resumo.despesas
        ) +
        ' • Receitas: ' +
        formatarDinheiroInsightV31_(
          resumo.receitas
        ) +
        ' • Soma dos valores: ' +
        formatarDinheiroInsightV31_(
          resumo.valorTotal
        )
    ];

    const rows =
      Array.isArray(
        data.resultados
      )
        ? data.resultados.slice(
            0,
            5
          )
        : [];

    rows.forEach(
      (
        item,
        index
      ) => {
        lines.push(
          (
            index + 1
          ) +
          '. ' +
          (
            item.dataUsada ||
            item.data ||
            ''
          ) +
          ' • ' +
          item.descricao +
          ' • ' +
          item.categoria +
          ' • ' +
          formatarDinheiroInsightV31_(
            item.valor
          )
        );
      }
    );

    return lines.join(
      '\n'
    );
  }

  if (
    result.tipo ===
      'RankingAgrupado'
  ) {
    const ranking =
      Array.isArray(
        data.ranking
      )
        ? data.ranking
        : [];

    if (!ranking.length) {
      return 'Nenhum grupo encontrado para os filtros informados.';
    }

    return (
      'Ranking por ' +
      data.agrupamento +
      ':\n' +
      ranking
        .slice(
          0,
          10
        )
        .map(item =>
          '#' +
          item.posicao +
          ' ' +
          item.rotulo +
          ' • ' +
          data.metrica +
          ': ' +
          (
            data.metrica ===
              'quantidade'
              ? item.quantidade
              : formatarDinheiroInsightV31_(
                  valorMetricaGrupoV52_(
                    item,
                    data.metrica
                  )
                )
          )
        )
        .join(
          '\n'
        )
    );
  }

  if (
    result.tipo ===
      'MaioresLancamentos'
  ) {
    const ranking =
      Array.isArray(
        data.ranking
      )
        ? data.ranking
        : [];

    if (!ranking.length) {
      return 'Nenhum lancamento encontrado para os filtros informados.';
    }

    return ranking
      .map(item =>
        '#' +
        item.posicao +
        ' ' +
        (
          item.dataUsada ||
          item.data ||
          ''
        ) +
        ' • ' +
        item.descricao +
        ' • ' +
        item.categoria +
        ' • ' +
        formatarDinheiroInsightV31_(
          item.valor
        )
      )
      .join(
        '\n'
      );
  }

  if (
    result.tipo ===
      'CompararPeriodos'
  ) {
    const comp =
      data.comparacao || {};

    const lines = [
      'Comparacao concluida.',
      'Despesas: ' +
        formatarDinheiroInsightV31_(
          comp.despesas &&
          comp.despesas.anterior
        ) +
        ' -> ' +
        formatarDinheiroInsightV31_(
          comp.despesas &&
          comp.despesas.atual
        ) +
        ' • Delta ' +
        formatarDinheiroInsightV31_(
          comp.despesas &&
          comp.despesas.delta
        ) +
        ' • ' +
        formatarPercentualV53_(
          comp.despesas &&
          comp.despesas.percentual
        ),
      'Receitas: ' +
        formatarDinheiroInsightV31_(
          comp.receitas &&
          comp.receitas.anterior
        ) +
        ' -> ' +
        formatarDinheiroInsightV31_(
          comp.receitas &&
          comp.receitas.atual
        ) +
        ' • Delta ' +
        formatarDinheiroInsightV31_(
          comp.receitas &&
          comp.receitas.delta
        )
    ];

    const groups =
      Array.isArray(
        data.grupos
      )
        ? data.grupos.slice(
            0,
            5
          )
        : [];

    groups.forEach(item => {
      lines.push(
        item.rotulo +
        ': ' +
        formatarDinheiroInsightV31_(
          item.anterior
        ) +
        ' -> ' +
        formatarDinheiroInsightV31_(
          item.atual
        ) +
        ' • Delta ' +
        formatarDinheiroInsightV31_(
          item.delta
        )
      );
    });

    return lines.join(
      '\n'
    );
  }

  const ranking =
    Array.isArray(
      data.ranking
    )
      ? data.ranking
      : [];

  if (!ranking.length) {
    return 'Nenhuma categoria apresentou crescimento nos periodos comparados.';
  }

  return (
    'Categorias que mais cresceram:\n' +
    ranking
      .slice(
        0,
        10
      )
      .map(item =>
        '#' +
        item.posicao +
        ' ' +
        item.rotulo +
        ' • ' +
        formatarDinheiroInsightV31_(
          item.anterior
        ) +
        ' -> ' +
        formatarDinheiroInsightV31_(
          item.atual
        ) +
        ' • Aumento ' +
        formatarDinheiroInsightV31_(
          item.delta
        ) +
        ' • ' +
        formatarPercentualV53_(
          item.percentual
        )
      )
      .join(
        '\n'
      )
  );
}

function montarPromptConsultaAvancadaV53_(
  pergunta,
  result
) {
  return {
    systemText: [
      'Voce e a camada narrativa de busca financeira avancada do Finance AI Lite.',
      'Responda em portugues do Brasil.',
      'Use EXCLUSIVAMENTE o RESULTADO DETERMINISTICO fornecido.',
      'Nao invente lancamentos, valores, datas, percentuais, categorias, contas, cartoes ou causas.',
      'Nao recalcule somas, rankings, deltas ou percentuais.',
      'Se percentual vier null, diga que nao existe base comparavel; nao transforme isso em infinito ou 100%.',
      'Diferencie claramente receita de despesa.',
      'Quando houver ranking, preserve a ordem determinada pelo codigo.',
      'Quando houver comparacao, deixe claro qual periodo e anterior e qual e atual.',
      'Se nao houver resultados, diga isso diretamente.',
      'Nao altere a planilha e nao sugira que a consulta realizou qualquer mutacao.',
      'Seja objetivo e comece respondendo diretamente a pergunta.'
    ].join(
      '\n'
    ),
    userText:
      'PERGUNTA ORIGINAL:\n' +
      String(
        pergunta || ''
      ) +
      '\n\nRESULTADO DETERMINISTICO:\n' +
      JSON.stringify(
        cortarPayloadConsultaV53_(
          result
        )
      )
  };
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 5.4
// Metadados estruturados para apresentacao no Web App.
// Nenhum calculo financeiro novo e realizado nesta camada.
// ===================================================================

function formatarDataUxV54_(value) {
  const key = String(value || '').trim();
  const match = key.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return match
    ? match[3] + '/' + match[2] + '/' + match[1]
    : key;
}

function rotuloPeriodoUxV54_(nome) {
  const map = {
    Tudo: 'Todo o periodo',
    Hoje: 'Hoje',
    Ontem: 'Ontem',
    EstaSemana: 'Esta semana',
    SemanaPassada: 'Semana passada',
    EsteMes: 'Este mes',
    MesPassado: 'Mes passado',
    Ultimos7Dias: 'Ultimos 7 dias',
    Ultimos30Dias: 'Ultimos 30 dias',
    Ultimos90Dias: 'Ultimos 90 dias',
    EsteAno: 'Este ano',
    AnoPassado: 'Ano passado',
    UltimosNMeses: 'Ultimos meses',
    Intervalo: 'Intervalo'
  };
  return map[String(nome || '')] || String(nome || '') || 'Periodo';
}

function descreverPeriodoUxV54_(periodo) {
  const p = periodo || {};
  const nome = rotuloPeriodoUxV54_(p.nome);
  const inicio = formatarDataUxV54_(p.inicio);
  const fim = formatarDataUxV54_(p.fim);

  if (inicio && fim) {
    if (inicio === fim) {
      return nome + ' · ' + inicio;
    }
    return nome + ' · ' + inicio + ' a ' + fim;
  }
  return nome;
}

function adicionarFiltroUxV54_(filtros, rotulo, valor) {
  const text = String(
    valor === undefined || valor === null
      ? ''
      : valor
  ).trim();

  if (!text || normalizarTexto_(text) === 'nao informado') {
    return;
  }

  filtros.push({
    rotulo: String(rotulo || ''),
    valor: text
  });
}

function filtrosConsultaUxV54_(tx) {
  const filtros = [];

  adicionarFiltroUxV54_(filtros, 'Tipo', textoOpcionalBuscaV53_(tx.buscaTipo));
  adicionarFiltroUxV54_(filtros, 'Descricao', textoOpcionalBuscaV53_(tx.buscaDescricao));
  adicionarFiltroUxV54_(filtros, 'Texto', textoOpcionalBuscaV53_(tx.buscaTextoLivre));
  adicionarFiltroUxV54_(filtros, 'Categoria', textoOpcionalBuscaV53_(tx.buscaCategoria));
  adicionarFiltroUxV54_(filtros, 'Conta', textoOpcionalBuscaV53_(tx.buscaConta));
  adicionarFiltroUxV54_(filtros, 'Cartao', textoOpcionalBuscaV53_(tx.buscaCartao));
  adicionarFiltroUxV54_(filtros, 'Pagamento', textoOpcionalBuscaV53_(tx.buscaMeioPagamento));

  const value = numeroFinanceiroOpcionalBuscaV53_(tx.buscaValor);
  const min = numeroFinanceiroOpcionalBuscaV53_(tx.buscaValorMin);
  const max = numeroFinanceiroOpcionalBuscaV53_(tx.buscaValorMax);

  if (value !== null) {
    adicionarFiltroUxV54_(filtros, 'Valor', formatarDinheiroInsightV31_(value));
  }
  if (min !== null) {
    adicionarFiltroUxV54_(filtros, 'Valor minimo', formatarDinheiroInsightV31_(min));
  }
  if (max !== null) {
    adicionarFiltroUxV54_(filtros, 'Valor maximo', formatarDinheiroInsightV31_(max));
  }

  if (tx.buscaSomenteParceladas === true) {
    adicionarFiltroUxV54_(filtros, 'Parcelamento', 'Somente parceladas');
  }

  adicionarFiltroUxV54_(
    filtros,
    'Data usada',
    textoOpcionalBuscaV53_(tx.buscaCampoData) || 'Financeira'
  );

  if (
    tx.consultaAvancada === 'RankingAgrupado' ||
    tx.consultaAvancada === 'CompararPeriodos'
  ) {
    adicionarFiltroUxV54_(
      filtros,
      'Agrupamento',
      textoOpcionalBuscaV53_(tx.buscaAgruparPor)
    );
  }

  return filtros;
}

function tituloConsultaUxV54_(tipo) {
  const map = {
    Busca: 'Resultado da busca',
    RankingAgrupado: 'Ranking financeiro',
    MaioresLancamentos: 'Maiores lancamentos',
    CompararPeriodos: 'Comparacao de periodos',
    CrescimentoCategorias: 'Categorias que mais cresceram'
  };
  return map[String(tipo || '')] || 'Consulta financeira';
}

function detectarVazioConsultaUxV54_(tipo, dados) {
  const d = dados || {};

  if (tipo === 'Busca') {
    return Number(d.totalSemLimite || d.total || 0) === 0;
  }

  if (
    tipo === 'RankingAgrupado' ||
    tipo === 'MaioresLancamentos' ||
    tipo === 'CrescimentoCategorias'
  ) {
    return !(Array.isArray(d.ranking) && d.ranking.length);
  }

  return false;
}

function contarResultadosConsultaUxV54_(tipo, dados) {
  const d = dados || {};

  if (tipo === 'Busca') {
    return Number(d.totalSemLimite || d.total || 0);
  }

  if (
    tipo === 'RankingAgrupado' ||
    tipo === 'MaioresLancamentos' ||
    tipo === 'CrescimentoCategorias'
  ) {
    return Array.isArray(d.ranking) ? d.ranking.length : 0;
  }

  if (tipo === 'CompararPeriodos') {
    return Array.isArray(d.grupos) ? d.grupos.length : 0;
  }

  return 0;
}

function montarMetaConsultaAvancadaV54_(tx, result, pergunta) {
  const tipo = String(tx.consultaAvancada || '');
  const dados = result && result.dados ? result.dados : {};

  const ux = {
    versao: '5.4',
    tipo: tipo,
    titulo: tituloConsultaUxV54_(tipo),
    pergunta: String(pergunta || ''),
    filtros: filtrosConsultaUxV54_(tx),
    vazio: detectarVazioConsultaUxV54_(tipo, dados),
    total: contarResultadosConsultaUxV54_(tipo, dados),
    periodo: '',
    periodoAnterior: '',
    periodoAtual: ''
  };

  if (dados.periodo) {
    ux.periodo = descreverPeriodoUxV54_(dados.periodo);
  }

  if (dados.anterior) {
    ux.periodoAnterior = descreverPeriodoUxV54_(
      dados.anterior.periodo ||
      dados.anterior
    );
  }

  if (dados.atual) {
    ux.periodoAtual = descreverPeriodoUxV54_(
      dados.atual.periodo ||
      dados.atual
    );
  }

  if (tipo === 'RankingAgrupado') {
    ux.agrupamento = String(dados.agrupamento || tx.buscaAgruparPor || '');
    ux.metrica = String(dados.metrica || tx.buscaMetrica || '');
  }

  if (
    tipo === 'MaioresLancamentos' ||
    tipo === 'RankingAgrupado' ||
    tipo === 'CrescimentoCategorias'
  ) {
    ux.topN = topNV53_(tx, tipo === 'MaioresLancamentos' ? 1 : 10);
  }

  return ux;
}

function processarConsultaAvancadaV53_(
  tx,
  textoOriginal,
  options
) {
  const opts =
    options || {};

  const pergunta =
    String(
      tx.perguntaLivre ||
      textoOriginal ||
      ''
    ).trim();

  const result =
    executarConsultaAvancadaV53_(
      tx,
      opts.referencia ||
        new Date()
    );

  if (
    !result.ok ||
    !result.dados ||
    result.dados.ok ===
      false
  ) {
    return {
      ok: false,
      mensagem:
        String(
          result &&
          result.dados &&
          result.dados.erro ||
          result &&
          result.erro ||
          'Nao foi possivel executar a consulta avancada.'
        ),
      consultaAvancada:
        tx.consultaAvancada
    };
  }

  const fallback =
    fallbackConsultaAvancadaV53_(
      result
    );

  let resposta =
    fallback;

  let usouFallback =
    true;

  if (
    opts.usarGemini !==
      false
  ) {
    try {
      const prompt =
        montarPromptConsultaAvancadaV53_(
          pergunta,
          result
        );

      const narrativa =
        chamarGeminiTexto_(
          prompt.systemText,
          prompt.userText,
          1400
        );

      if (
        narrativa &&
        String(
          narrativa
        ).trim()
      ) {
        resposta =
          String(
            narrativa
          ).trim();

        usouFallback =
          false;
      }
    } catch (e) {
      console.error(
        'Consulta avancada: Gemini indisponivel; usando fallback deterministico. ' +
        e
      );
    }
  }

  if (
    opts.registrarConversa !==
      false
  ) {
    registrarConversaIA_(
      pergunta ||
      tx.consultaAvancada,
      resposta,
      'ConsultaAvancada'
    );
  }

  return {
    ok: true,
    mensagem:
      resposta,
    consultaAvancada:
      tx.consultaAvancada,
    fallback:
      usouFallback,
    dados:
      result.dados,
    ux:
      montarMetaConsultaAvancadaV54_(
        tx,
        result,
        pergunta
      )
  };
}

// ===================================================================
// FINANCE AI LITE v1.2 - FASE 3.2
// Insights conversacionais ancorados no motor deterministico 3.1
// ===================================================================

function normalizarConsultaInsightV32_(
  tipo
) {
  const allowed = [
    'Resumo',
    'MaiorAlerta',
    'GastosAcimaNormal',
    'MudancasMes',
    'Economia',
    'Positivos'
  ];

  return allowed.includes(
    tipo
  )
    ? tipo
    : 'Resumo';
}

function insightEhAlertaV32_(
  item
) {
  if (!item) {
    return false;
  }

  return ![
    'Positivo',
    'Geral'
  ].includes(
    String(
      item.tipo || ''
    )
  );
}

function selecionarInsightsConversacionaisV32_(
  insights,
  tipoConsulta,
  limite
) {
  const tipo =
    normalizarConsultaInsightV32_(
      tipoConsulta
    );

  const max =
    Math.max(
      1,
      Math.min(
        8,
        Number(
          limite || 5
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
    ).slice();

  // O motor 3.1 ja entrega score decrescente.
  source.sort(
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

  let selected = [];

  if (
    tipo ===
      'MaiorAlerta'
  ) {
    selected =
      source
        .filter(
          insightEhAlertaV32_
        )
        .slice(
          0,
          1
        );

    if (!selected.length) {
      selected =
        source.slice(
          0,
          1
        );
    }
  } else if (
    tipo ===
      'GastosAcimaNormal'
  ) {
    const tipos = new Set([
      'Anomalia',
      'Ritmo',
      'Categoria',
      'Orcamento',
      'Concentracao',
      'Cartao'
    ]);

    selected =
      source.filter(
        item =>
          tipos.has(
            item.tipo
          )
      );
  } else if (
    tipo ===
      'MudancasMes'
  ) {
    const tipos = new Set([
      'Resultado',
      'Ritmo',
      'Categoria',
      'Cartao',
      'Concentracao',
      'Positivo',
      'Poupanca'
    ]);

    selected =
      source.filter(
        item =>
          tipos.has(
            item.tipo
          )
      );
  } else if (
    tipo ===
      'Economia'
  ) {
    const tipos = new Set([
      'Orcamento',
      'Categoria',
      'Concentracao',
      'Anomalia',
      'Cartao',
      'Ritmo',
      'Resultado',
      'Poupanca'
    ]);

    selected =
      source.filter(
        item =>
          tipos.has(
            item.tipo
          ) &&
          item.tipo !==
            'Positivo'
      );
  } else if (
    tipo ===
      'Positivos'
  ) {
    selected =
      source.filter(
        item =>
          item.tipo ===
            'Positivo'
      );
  } else {
    selected =
      source;
  }

  selected =
    selected.slice(
      0,
      max
    );

  return selected;
}

function resumoDeterministicoInsightsV32_(
  contexto
) {
  const metricas =
    (
      contexto &&
      contexto.metricas
    ) || {};

  const comparativo =
    (
      contexto &&
      contexto.comparativo
    ) || {};

  const padroes =
    (
      contexto &&
      contexto.padroes
    ) || {};

  return {
    competencia:
      contexto &&
      contexto.mesReferencia instanceof
        Date
        ? Utilities.formatDate(
            contexto.mesReferencia,
            FINANCE_AI.TIMEZONE,
            'yyyy-MM'
          )
        : '',
    receitas:
      Number(
        metricas.receitas || 0
      ),
    despesas:
      Number(
        metricas.despesas || 0
      ),
    resultado:
      Number(
        metricas.resultado || 0
      ),
    taxaPoupanca:
      Number(
        metricas.taxaPoupanca || 0
      ),
    statusFinanceiro:
      String(
        comparativo
          .statusFinanceiro ||
        ''
      ),
    gastoAtualComparavel:
      Number(
        padroes
          .gastoAtual ||
        0
      ),
    gastoAnteriorComparavel:
      Number(
        padroes
          .gastoAnteriorComparavel ||
        0
      ),
    variacaoTotal:
      padroes
        .variacaoTotal ===
        null ||
      padroes
        .variacaoTotal ===
        undefined
        ? null
        : Number(
            padroes
              .variacaoTotal
          ),
    maiorCategoria:
      comparativo
        .maiorCategoria ||
      null,
    participacaoMaiorCategoria:
      Number(
        comparativo
          .participacaoMaiorCategoria ||
        0
      )
  };
}

function formatarInsightLinhaV32_(
  item,
  index
) {
  return (
    (
      index + 1
    ) +
    '. [' +
    item.prioridade +
    '] ' +
    item.titulo +
    '\n' +
    item.insight +
    '\nEvidencia: ' +
    item.evidencia +
    '\nAcao sugerida: ' +
    item.recomendacao
  );
}

function respostaDeterministicaInsightsV32_(
  tipoConsulta,
  selecionados,
  resumo
) {
  const tipo =
    normalizarConsultaInsightV32_(
      tipoConsulta
    );

  if (
    !Array.isArray(
      selecionados
    ) ||
    !selecionados.length
  ) {
    if (
      tipo ===
        'Positivos'
    ) {
      return (
        'Nao identifiquei um sinal positivo especifico forte o bastante nos criterios atuais. ' +
        'Isso nao significa que as financas estejam ruins; apenas que o motor nao gerou um insight positivo dedicado com os dados atuais.'
      );
    }

    return (
      'Nao encontrei um insight especifico para essa pergunta com os dados atuais. ' +
      'Os criterios deterministicos nao identificaram evidencia suficiente para afirmar algo sem extrapolar os dados.'
    );
  }

  let abertura =
    'Estes sao os principais insights encontrados:';

  if (
    tipo ===
      'MaiorAlerta'
  ) {
    abertura =
      'O principal ponto de atencao agora e:';
  } else if (
    tipo ===
      'GastosAcimaNormal'
  ) {
    abertura =
      'Os sinais de gasto acima do comportamento normal sao:';
  } else if (
    tipo ===
      'MudancasMes'
  ) {
    abertura =
      'As mudancas mais relevantes em relacao ao periodo comparavel sao:';
  } else if (
    tipo ===
      'Economia'
  ) {
    abertura =
      'Os pontos com maior potencial de reducao de despesas sao:';
  } else if (
    tipo ===
      'Positivos'
  ) {
    abertura =
      'Os principais sinais positivos sao:';
  }

  const linhas =
    selecionados.map(
      formatarInsightLinhaV32_
    );

  const status =
    resumo &&
    resumo.statusFinanceiro
      ? (
          '\n\nStatus financeiro calculado: ' +
          resumo.statusFinanceiro +
          '.'
        )
      : '';

  return (
    abertura +
    '\n\n' +
    linhas.join(
      '\n\n'
    ) +
    status
  );
}

function montarPromptInsightsV32_(
  tipoConsulta,
  pergunta,
  selecionados,
  resumo
) {
  const systemText = [
    'Voce e a camada conversacional de insights do Finance AI Lite.',
    'Responda em portugues do Brasil.',
    'Use EXCLUSIVAMENTE os INSIGHTS DETERMINISTICOS e o RESUMO DETERMINISTICO fornecidos.',
    'Nao invente numeros, causas, datas, categorias, saldos, previsoes ou recomendacoes que nao estejam presentes nesses dados.',
    'Nao recalcule valores; preserve os numeros e evidencias recebidos.',
    'As prioridades e recomendacoes-base foram definidas pelo codigo e nao devem ser alteradas.',
    'Se nao houver insight suficiente para responder, diga claramente que os dados atuais nao sustentam uma conclusao.',
    'Nao recomende investimentos, ativos ou produtos financeiros.',
    'Quando a pergunta for sobre economia, fale apenas em reducao/controle de despesas.',
    'Seja objetivo: comece pela conclusao, depois mostre a evidencia e finalize com a acao pratica suportada pelos dados.',
    'Evite linguagem alarmista.'
  ].join(
    '\n'
  );

  const userText =
    'TIPO DE CONSULTA:\n' +
    normalizarConsultaInsightV32_(
      tipoConsulta
    ) +
    '\n\nPERGUNTA:\n' +
    String(
      pergunta || ''
    ) +
    '\n\nRESUMO DETERMINISTICO:\n' +
    JSON.stringify(
      resumo
    ) +
    '\n\nINSIGHTS DETERMINISTICOS SELECIONADOS:\n' +
    JSON.stringify(
      selecionados
    );

  return {
    systemText:
      systemText,
    userText:
      userText
  };
}

function processarConsultaInsights_(
  tx,
  textoOriginal
) {
  const tipo =
    normalizarConsultaInsightV32_(
      tx.consultaInsight
    );

  const pergunta =
    String(
      tx.perguntaLivre ||
      textoOriginal ||
      ''
    ).trim();

  const contexto =
    montarContextoInsightsV31_();

  const todosInsights =
    gerarInsightsDeterministicosV31_(
      contexto
    );

  const selecionados =
    selecionarInsightsConversacionaisV32_(
      todosInsights,
      tipo,
      tipo ===
        'MaiorAlerta'
        ? 1
        : 5
    );

  const resumo =
    resumoDeterministicoInsightsV32_(
      contexto
    );

  const fallback =
    respostaDeterministicaInsightsV32_(
      tipo,
      selecionados,
      resumo
    );

  // Se nao houver um insight focal para a consulta, nao chamamos IA
  // apenas para "encher" a resposta.
  if (
    !selecionados.length
  ) {
    registrarConversaIA_(
      pergunta ||
      tipo,
      fallback,
      'ConsultaInsights'
    );

    return {
      ok: true,
      mensagem:
        fallback,
      consultaInsight:
        tipo,
      insightsUsados:
        0,
      fallback:
        true
    };
  }

  const prompt =
    montarPromptInsightsV32_(
      tipo,
      pergunta,
      selecionados,
      resumo
    );

  let resposta = '';

  try {
    resposta =
      chamarGeminiTexto_(
        prompt.systemText,
        prompt.userText,
        1100
      );
  } catch (e) {
    console.error(
      'Falha na narrativa de insights: ' +
      e
    );

    resposta =
      fallback;
  }

  if (!resposta) {
    resposta =
      fallback;
  }

  registrarConversaIA_(
    pergunta ||
    tipo,
    resposta,
    'ConsultaInsights'
  );

  return {
    ok: true,
    mensagem:
      resposta,
    consultaInsight:
      tipo,
    insightsUsados:
      selecionados.length,
    fallback:
      resposta ===
      fallback,
    idsInsights:
      selecionados.map(
        item =>
          item.id
      )
  };
}


function processarConsultaLivre_(tx, textoOriginal) {
  const pergunta =
    String(
      tx.perguntaLivre ||
      textoOriginal ||
      ''
    ).trim();

  if (!pergunta) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Qual pergunta financeira voce quer fazer?'
    };
  }

  const snapshot =
    montarSnapshotInteligente_();

  const historico =
    obterHistoricoConversacional_(6);

  const systemText = [
    'Voce e a camada conversacional do Finance AI Lite.',
    'Responda em portugues do Brasil.',
    'Use EXCLUSIVAMENTE os dados do snapshot e do historico fornecidos.',
    'Nao invente saldos, datas, valores, padroes ou previsoes.',
    'Se os dados nao forem suficientes, diga claramente que faltam dados.',
    'Nao altere nenhum dado.',
    'Nao recomende ativos, produtos financeiros especificos ou investimentos.',
    'Quando houver forecast, diferencie valor conhecido de estimativa.',
    'Quando houver risco de dupla contagem entre fatura, assinatura e transacao, explique a separacao.',
    'Se fizer conta derivada, explicite a premissa de forma curta.',
    'Seja objetivo, mas explique o raciocinio financeiro relevante.'
  ].join('\n');

  const userText =
    'SNAPSHOT FINANCEIRO:\n' +
    JSON.stringify(snapshot) +
    '\n\nHISTORICO RECENTE:\n' +
    JSON.stringify(historico) +
    '\n\nPERGUNTA:\n' +
    pergunta;

  let resposta;

  try {
    resposta =
      chamarGeminiTexto_(
        systemText,
        userText,
        1800
      );
  } catch (e) {
    return {
      ok: false,
      mensagem:
        'Nao foi possivel gerar a resposta conversacional: ' +
        e.message
    };
  }

  if (!resposta) {
    return {
      ok: false,
      mensagem:
        'A IA nao retornou uma resposta.'
    };
  }

  registrarConversaIA_(
    pergunta,
    resposta,
    'ConsultaLivre'
  );

  return {
    ok: true,
    mensagem:
      resposta
  };
}

function tituloRelatorio_(tipo) {
  const map = {
    ResumoMensal:
      'Resumo Financeiro Mensal',
    DiagnosticoCompleto:
      'Diagnostico Financeiro Completo',
    Forecast:
      'Relatorio de Forecast Financeiro',
    OrcamentosMetas:
      'Orcamentos e Metas',
    Assinaturas:
      'Relatorio de Assinaturas',
    Executivo:
      'Relatorio Executivo Financeiro'
  };

  return (
    map[tipo] ||
    'Relatorio Financeiro'
  );
}

function promptRelatorio_(tipo) {
  const base = [
    'Use somente os dados do snapshot.',
    'Nao invente valores ou eventos.',
    'Diferencie fatos registrados, indicadores calculados e estimativas.',
    'Se houver pouco historico, declare a baixa confianca.',
    'Nao recomende produtos financeiros especificos.',
    'Escreva um relatorio em portugues do Brasil com titulos curtos e bullets quando util.'
  ];

  const focos = {
    ResumoMensal: [
      'Foque no mes atual.',
      'Inclua receitas, despesas, resultado, taxa de poupanca, maiores categorias, compromissos e pontos de atencao.'
    ],
    DiagnosticoCompleto: [
      'Integre fluxo mensal, orcamentos, faturas, assinaturas, metas, padroes, anomalias e forecast.',
      'Feche com prioridades praticas de controle financeiro, sem indicar investimentos.'
    ],
    Forecast: [
      'Foque no forecast de 3 meses.',
      'Explique receitas previstas, despesas estimadas, faturas, saldo apos compromissos e nivel de confianca.'
    ],
    OrcamentosMetas: [
      'Foque em orcamentos e metas.',
      'Mostre categorias em alerta, progresso das metas, restante e aporte mensal necessario quando houver prazo.'
    ],
    Assinaturas: [
      'Foque nas assinaturas ativas.',
      'Mostre custo mensal/anual, proximas cobrancas, concentracao de gasto e simulacoes apenas se estiverem diretamente suportadas pelos dados.'
    ],
    Executivo: [
      'Produza uma visao executiva concisa.',
      'Destaque situacao atual, principais numeros, riscos, compromissos e perspectiva de 3 meses.'
    ]
  };

  return base
    .concat(
      focos[tipo] ||
      focos.Executivo
    )
    .join('\n');
}

function salvarRelatorio_(
  tipo,
  titulo,
  conteudo,
  origem
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.REPORTS
    );

  configurarRelatorios_(sheet);

  const periodo =
    Utilities.formatDate(
      new Date(),
      FINANCE_AI.TIMEZONE,
      'yyyy-MM'
    );

  const id =
    Utilities.getUuid();

  sheet.appendRow([
    id,
    new Date(),
    tipo,
    periodo,
    titulo,
    conteudo,
    FINANCE_AI.MODEL,
    origem || 'Assistente'
  ]);

  const row =
    sheet.getLastRow();

  sheet
    .getRange(row, 2)
    .setNumberFormat(
      'dd/MM/yyyy HH:mm'
    );

  sheet
    .getRange(row, 6)
    .setWrap(true);

  return {
    id: id,
    row: row,
    periodo: periodo
  };
}

function gerarRelatorioInteligente_(
  tipo,
  origem
) {
  const allowed = [
    'ResumoMensal',
    'DiagnosticoCompleto',
    'Forecast',
    'OrcamentosMetas',
    'Assinaturas',
    'Executivo'
  ];

  const tipoFinal =
    allowed.includes(tipo)
      ? tipo
      : 'Executivo';

  atualizarResumoFinanceiro_();

  const snapshot =
    montarSnapshotInteligente_();

  const titulo =
    tituloRelatorio_(
      tipoFinal
    );

  const systemText = [
    'Voce gera relatorios para o Finance AI Lite.',
    promptRelatorio_(
      tipoFinal
    )
  ].join('\n');

  const userText =
    'TIPO DE RELATORIO: ' +
    tipoFinal +
    '\n\nSNAPSHOT FINANCEIRO:\n' +
    JSON.stringify(snapshot);

  const conteudo =
    chamarGeminiTexto_(
      systemText,
      userText,
      2600
    );

  if (!conteudo) {
    throw new Error(
      'A IA nao retornou conteudo para o relatorio.'
    );
  }

  const registro =
    salvarRelatorio_(
      tipoFinal,
      titulo,
      conteudo,
      origem || 'Assistente'
    );

  return {
    tipo:
      tipoFinal,
    titulo:
      titulo,
    conteudo:
      conteudo,
    registro:
      registro
  };
}

function processarGeracaoRelatorio_(
  tx,
  textoOriginal
) {
  const tipo =
    String(
      tx.tipoRelatorio ||
      'Executivo'
    );

  let resultado;

  try {
    resultado =
      gerarRelatorioInteligente_(
        tipo,
        'Assistente'
      );
  } catch (e) {
    return {
      ok: false,
      mensagem:
        'Nao foi possivel gerar o relatorio: ' +
        e.message
    };
  }

  registrarConversaIA_(
    textoOriginal,
    resultado.conteudo,
    'GerarRelatorio'
  );

  return {
    ok: true,
    mensagem:
      resultado.titulo +
      '\n\n' +
      resultado.conteudo +
      '\n\nRelatorio salvo na aba Relatorios.'
  };
}

function gerarRelatorioMensal() {
  const result =
    gerarRelatorioInteligente_(
      'ResumoMensal',
      'Menu'
    );

  SpreadsheetApp.getUi().alert(
    result.titulo,
    'Relatorio gerado e salvo na aba Relatorios.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function gerarRelatorioDiagnostico() {
  const result =
    gerarRelatorioInteligente_(
      'DiagnosticoCompleto',
      'Menu'
    );

  SpreadsheetApp.getUi().alert(
    result.titulo,
    'Relatorio gerado e salvo na aba Relatorios.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function gerarRelatorioForecast() {
  const result =
    gerarRelatorioInteligente_(
      'Forecast',
      'Menu'
    );

  SpreadsheetApp.getUi().alert(
    result.titulo,
    'Relatorio gerado e salvo na aba Relatorios.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function appendHeadingDoc_(body, texto, nivel) {
  const headingMap = {
    1:
      DocumentApp
        .ParagraphHeading
        .HEADING1,
    2:
      DocumentApp
        .ParagraphHeading
        .HEADING2,
    3:
      DocumentApp
        .ParagraphHeading
        .HEADING3
  };

  body
    .appendParagraph(
      String(texto || '')
    )
    .setHeading(
      headingMap[nivel] ||
      DocumentApp
        .ParagraphHeading
        .HEADING2
    );
}

function appendLinhaDoc_(body, label, valor) {
  body.appendParagraph(
    String(label || '') +
    ': ' +
    String(valor || '')
  );
}

function obterOuCriarDocumentoNotebookLM_() {
  const props =
    PropertiesService
      .getScriptProperties();

  const key =
    'FINANCE_AI_NOTEBOOKLM_DOC_ID';

  const existing =
    props.getProperty(key);

  if (existing) {
    try {
      return DocumentApp.openById(
        existing
      );
    } catch (e) {
      props.deleteProperty(key);
    }
  }

  const doc =
    DocumentApp.create(
      'Finance AI - Fonte NotebookLM'
    );

  props.setProperty(
    key,
    doc.getId()
  );

  return doc;
}

function atualizarFonteNotebookLM_() {
  atualizarResumoFinanceiro_();

  const snapshot =
    montarSnapshotInteligente_();

  const relatorios =
    obterRelatoriosRecentesSnapshot_(5);

  const doc =
    obterOuCriarDocumentoNotebookLM_();

  const body =
    doc.getBody();

  body.clear();

  body
    .appendParagraph(
      'Finance AI - Base de Conhecimento'
    )
    .setHeading(
      DocumentApp
        .ParagraphHeading
        .TITLE
    );

  body.appendParagraph(
    'Atualizado em ' +
    Utilities.formatDate(
      new Date(),
      FINANCE_AI.TIMEZONE,
      'dd/MM/yyyy HH:mm:ss'
    )
  );

  body.appendParagraph(
    'Esta fonte e gerada automaticamente pelo Finance AI Lite. Valores de forecast sao estimativas; saldos, faturas, transacoes, orcamentos, assinaturas e metas refletem os dados registrados na planilha.'
  );

  appendHeadingDoc_(
    body,
    'Resumo financeiro atual',
    1
  );

  appendLinhaDoc_(
    body,
    'Receitas do mes',
    formatarBRL_(
      snapshot.analiseCompleta.receitas
    )
  );

  appendLinhaDoc_(
    body,
    'Despesas do mes',
    formatarBRL_(
      snapshot.analiseCompleta.despesas
    )
  );

  appendLinhaDoc_(
    body,
    'Resultado',
    formatarBRL_(
      snapshot.analiseCompleta.resultado
    )
  );

  appendLinhaDoc_(
    body,
    'Taxa de poupanca',
    Number(
      snapshot
        .analiseCompleta
        .taxaPoupancaPercentual ||
      0
    )
      .toFixed(1)
      .replace('.', ',') +
    '%'
  );

  appendLinhaDoc_(
    body,
    'Saldo total em contas',
    formatarBRL_(
      snapshot
        .analiseCompleta
        .saldoContas
    )
  );

  appendLinhaDoc_(
    body,
    'Faturas abertas',
    formatarBRL_(
      snapshot
        .analiseCompleta
        .faturasAbertas
    )
  );

  appendLinhaDoc_(
    body,
    'Situacao',
    snapshot
      .analiseCompleta
      .situacao
  );

  appendHeadingDoc_(
    body,
    'Contas e saldos',
    1
  );

  if (!snapshot.saldos.length) {
    body.appendParagraph(
      'Sem dados de saldos.'
    );
  } else {
    snapshot.saldos.forEach(item => {
      body.appendListItem(
        item.conta +
        ' — saldo calculado ' +
        formatarBRL_(
          item.saldoCalculado
        )
      );
    });
  }

  appendHeadingDoc_(
    body,
    'Faturas',
    1
  );

  if (!snapshot.faturas.length) {
    body.appendParagraph(
      'Sem faturas cadastradas.'
    );
  } else {
    snapshot.faturas.forEach(item => {
      body.appendListItem(
        item.cartao +
        ' | ' +
        item.competencia +
        ' | vencimento ' +
        item.vencimento +
        ' | saldo ' +
        formatarBRL_(
          item.saldo
        ) +
        ' | ' +
        item.status
      );
    });
  }

  appendHeadingDoc_(
    body,
    'Orcamentos',
    1
  );

  if (!snapshot.orcamentos.length) {
    body.appendParagraph(
      'Sem orcamentos configurados.'
    );
  } else {
    snapshot.orcamentos.forEach(item => {
      body.appendListItem(
        item.categoria +
        ' — limite ' +
        formatarBRL_(
          item.orcamento
        ) +
        ' — gasto ' +
        formatarBRL_(
          item.gasto
        ) +
        ' — uso ' +
        Number(
          item.usoPercentual ||
          0
        )
          .toFixed(1)
          .replace('.', ',') +
        '% — ' +
        item.status
      );
    });
  }

  appendHeadingDoc_(
    body,
    'Assinaturas',
    1
  );

  snapshot.assinaturas.forEach(item => {
    body.appendListItem(
      item.servico +
      ' — ' +
      formatarBRL_(
        item.valor
      ) +
      ' — ' +
      item.frequencia +
      ' — dia ' +
      item.dia +
      ' — ' +
      item.status
    );
  });

  appendHeadingDoc_(
    body,
    'Metas financeiras',
    1
  );

  if (!snapshot.metas.length) {
    body.appendParagraph(
      'Sem metas cadastradas.'
    );
  } else {
    snapshot.metas.forEach(item => {
      body.appendListItem(
        item.nome +
        ' — alvo ' +
        formatarBRL_(
          item.valorAlvo
        ) +
        ' — acumulado ' +
        formatarBRL_(
          item.acumulado
        ) +
        ' — restante ' +
        formatarBRL_(
          item.restante
        ) +
        (
          item.dataAlvo
            ? ' — prazo ' +
              item.dataAlvo
            : ''
        ) +
        ' — ' +
        item.status
      );
    });
  }

  appendHeadingDoc_(
    body,
    'Padroes e anomalias',
    1
  );

  appendLinhaDoc_(
    body,
    'Variacao vs mes anterior no mesmo periodo',
    snapshot.padroes
      .variacaoPercentual ===
      null
      ? 'Dados insuficientes'
      : (
          Number(
            snapshot
              .padroes
              .variacaoPercentual
          )
            .toFixed(1)
            .replace('.', ',') +
          '%'
        )
  );

  appendLinhaDoc_(
    body,
    'Quantidade de anomalias',
    snapshot.padroes
      .quantidadeAnomalias
  );

  appendLinhaDoc_(
    body,
    'Tendencia da fatura',
    snapshot.padroes
      .tendenciaFatura
  );

  if (
    snapshot
      .padroes
      .anomalias &&
    snapshot
      .padroes
      .anomalias
      .length
  ) {
    snapshot.padroes
      .anomalias
      .forEach(item => {
        body.appendListItem(
          item.descricao +
          ' — ' +
          formatarBRL_(
            item.valor
          ) +
          ' — referencia ' +
          formatarBRL_(
            item.referencia
          )
        );
      });
  }

  appendHeadingDoc_(
    body,
    'Forecast de 3 meses',
    1
  );

  snapshot
    .forecast
    .meses
    .forEach(item => {
      body.appendListItem(
        item.competencia +
        ' — receitas previstas ' +
        formatarBRL_(
          item.receitasPrevistas
        ) +
        ' — despesas estimadas ' +
        formatarBRL_(
          item.despesaTotalEstimada
        ) +
        ' — resultado ' +
        formatarBRL_(
          item.resultadoEstimado
        ) +
        ' — faturas ' +
        formatarBRL_(
          item.faturasPrevistas
        ) +
        ' — saldo apos compromissos conhecidos ' +
        formatarBRL_(
          item.saldoAposCompromissosConhecidos
        )
      );
    });

  appendHeadingDoc_(
    body,
    'Transacoes recentes',
    1
  );

  if (
    !snapshot
      .transacoesRecentes
      .length
  ) {
    body.appendParagraph(
      'Sem transacoes recentes.'
    );
  } else {
    snapshot
      .transacoesRecentes
      .forEach(item => {
        body.appendListItem(
          item.data +
          ' | ' +
          item.tipo +
          ' | ' +
          item.descricao +
          ' | ' +
          item.categoria +
          ' | ' +
          formatarBRL_(
            item.valor
          ) +
          ' | ' +
          item.meioPagamento
        );
      });
  }

  appendHeadingDoc_(
    body,
    'Relatorios inteligentes recentes',
    1
  );

  if (!relatorios.length) {
    body.appendParagraph(
      'Nenhum relatorio inteligente gerado ainda.'
    );
  } else {
    relatorios.forEach(item => {
      appendHeadingDoc_(
        body,
        item.titulo +
        ' — ' +
        item.geradoEm,
        2
      );

      body.appendParagraph(
        item.conteudo
      );
    });
  }

  doc.saveAndClose();

  const finalDoc =
    DocumentApp.openById(
      doc.getId()
    );

  return {
    id:
      finalDoc.getId(),
    url:
      finalDoc.getUrl()
  };
}

function atualizarFonteNotebookLM() {
  let result;

  try {
    result =
      atualizarFonteNotebookLM_();
  } catch (e) {
    SpreadsheetApp.getUi().alert(
      'Finance AI Lite',
      'Nao foi possivel atualizar a fonte NotebookLM: ' +
      e.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }

  SpreadsheetApp.getUi().alert(
    'Fonte NotebookLM atualizada',
    'Documento: ' +
      result.url +
      '\n\nAdicione este Google Docs uma vez como fonte no NotebookLM. Depois, continue atualizando o mesmo documento por este menu.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function mostrarFonteNotebookLM() {
  const props =
    PropertiesService
      .getScriptProperties();

  const id =
    props.getProperty(
      'FINANCE_AI_NOTEBOOKLM_DOC_ID'
    );

  if (!id) {
    SpreadsheetApp.getUi().alert(
      'Finance AI Lite',
      'A fonte NotebookLM ainda nao foi criada. Use "Atualizar fonte NotebookLM".',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }

  try {
    const doc =
      DocumentApp.openById(id);

    SpreadsheetApp.getUi().alert(
      'Fonte NotebookLM',
      doc.getUrl(),
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {
    SpreadsheetApp.getUi().alert(
      'Finance AI Lite',
      'O documento salvo nao foi encontrado. Use "Atualizar fonte NotebookLM" para recria-lo.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}



// ===================================================================
// FINANCE AI LITE v1.2.5 RC3 F1
// CONSULTA DE FATURAS — ROTEAMENTO + CONTRATO
//
// Nesta etapa:
// - "fatura" deixa de cair em ConsultaAvancada;
// - PagamentoFatura mantém prioridade para mutações;
// - o schema focado passa a reconhecer tipo/cartão/competência/status;
// - ainda NÃO há leitura final da aba Faturas nem dos itens.
// ===================================================================

function processarConsultaFaturasRC3F1_(
  tx,
  textoOriginal
) {
  const faturas =
    obterFaturasSnapshot_();

  const consulta =
    montarConsultaFaturaRC3F2_(
      tx,
      textoOriginal,
      faturas,
      new Date()
    );

  const resultado =
    consultarFaturasDadosRC3F2_(
      faturas,
      consulta,
      new Date()
    );

  if (
    consulta.tipo ===
      'Itens' &&
    resultado.faturas &&
    resultado.faturas.length ===
      1
  ) {
    const alvo =
      resultado.faturas[0];

    resultado.itens =
      obterItensFaturaRC3F3_(
        alvo.cartao,
        alvo.competencia
      );

    resultado.totalItens =
      Math.round(
        resultado.itens.reduce(
          (total, item) =>
            total +
            Number(
              item.valor ||
              0
            ),
          0
        ) *
        100
      ) /
      100;
  }

  if (
    consulta.tipo ===
      'Itens' &&
    resultado.faturas &&
    resultado.faturas.length >
      1 &&
    !consulta.cartao
  ) {
    resultado.precisaCartao =
      true;
  }

  return {
    ok:
      resultado.ok,
    precisaRevisao:
      Boolean(
        resultado.precisaCartao
      ),
    mensagem:
      montarRespostaConsultaFaturasRC3F2_(
        resultado
      ),
    consultaFaturaRC3: {
      fase:
        'F3',
      operacao:
        'ConsultaFaturas',
      consulta:
        consulta.tipo,
      cartao:
        consulta.cartao,
      competencia:
        consulta.competencia,
      status:
        consulta.status,
      quantidade:
        resultado.faturas
          ? resultado.faturas.length
          : 0
    }
  };
}

function montarConsultaFaturaRC3F2_(
  tx,
  textoOriginal,
  faturas,
  agora
) {
  const texto =
    normalizarTexto_(
      textoOriginal ||
      tx.perguntaLivre ||
      ''
    );

  let tipo =
    String(
      tx.consultaFatura ||
      ''
    ).trim();

  if (
    (
      /\b(?:itens|gastos|compras|lancamentos|detalhes)\b/.test(
        texto
      ) ||
      /\b(?:o que tem|o que veio|o que esta|o que consta)\b/.test(
        texto
      )
    ) &&
    /\bfaturas?\b/.test(
      texto
    )
  ) {
    tipo = 'Itens';
  } else if (
    /\bproxim[ao]\b/.test(
      texto
    ) &&
    /\bfaturas?\b/.test(
      texto
    )
  ) {
    tipo = 'Proxima';
  } else if (
    /\b(?:quais|liste|mostrar|mostre)\b/.test(
      texto
    ) &&
    /\bfaturas?\b/.test(
      texto
    ) &&
    /\b(?:aberta|abertas|pendente|pendentes)\b/.test(
      texto
    )
  ) {
    tipo = 'Abertas';
  } else if (
    /\b(?:quanto|total)\b/.test(
      texto
    ) &&
    /\bfaturas?\b/.test(
      texto
    ) &&
    /\b(?:aberto|aberta|pagar|pendente|pendentes)\b/.test(
      texto
    )
  ) {
    tipo = 'TotalEmAberto';
  } else if (
    /\b(?:status|ja foi paga|foi paga|saldo da fatura|saldo de fatura)\b/.test(
      texto
    )
  ) {
    tipo = 'Status';
  }

  const tiposValidos = [
    'ResumoCompetencia',
    'Itens',
    'Abertas',
    'TotalEmAberto',
    'Proxima',
    'Status'
  ];

  if (
    !tiposValidos.includes(
      tipo
    )
  ) {
    tipo =
      'ResumoCompetencia';
  }

  const cartao =
    resolverCartaoConsultaFaturaRC3F2_(
      tx,
      textoOriginal,
      faturas
    );

  const competencia =
    resolverCompetenciaConsultaFaturaRC3F2_(
      tx,
      textoOriginal,
      agora,
      (
        tipo ===
          'ResumoCompetencia' ||
        tipo ===
          'Status' ||
        tipo ===
          'Itens'
      )
    );

  return {
    tipo:
      tipo,
    cartao:
      cartao,
    competencia:
      competencia,
    status:
      String(
        tx.statusFatura ||
        ''
      ).trim(),
    texto:
      String(
        textoOriginal ||
        ''
      )
  };
}

function resolverCartaoConsultaFaturaRC3F2_(
  tx,
  textoOriginal,
  faturas
) {
  const nomes = [];

  (faturas || [])
    .forEach(item => {
      const nome =
        String(
          item.cartao ||
          ''
        ).trim();

      if (
        nome &&
        !nomes.some(
          existente =>
            normalizarTexto_(
              existente
            ) ===
            normalizarTexto_(
              nome
            )
        )
      ) {
        nomes.push(
          nome
        );
      }
    });

  const informado =
    String(
      tx.cartaoFatura ||
      ''
    ).trim();

  const informadoNorm =
    normalizarTexto_(
      informado
    );

  if (
    informado &&
    ![
      'nao informado',
      'não informado'
    ].includes(
      informadoNorm
    )
  ) {
    const correspondencias =
      nomes.filter(nome => {
        const chave =
          normalizarTexto_(
            nome
          );

        return (
          chave ===
            informadoNorm ||
          informadoNorm.includes(
            chave
          ) ||
          chave.includes(
            informadoNorm
          )
        );
      });

    if (
      correspondencias.length ===
      1
    ) {
      return correspondencias[0];
    }
  }

  const texto =
    normalizarTexto_(
      textoOriginal ||
      ''
    );

  const encontrados =
    nomes.filter(nome => {
      const chave =
        normalizarTexto_(
          nome
        );

      return (
        chave &&
        texto.includes(
          chave
        )
      );
    });

  return (
    encontrados.length === 1
      ? encontrados[0]
      : ''
  );
}

function resolverCompetenciaConsultaFaturaRC3F2_(
  tx,
  textoOriginal,
  agora,
  usarAtualComoPadrao
) {
  const informada =
    String(
      tx.competenciaConsultaFatura ||
      ''
    ).trim();

  const textoOriginalStr =
    String(
      textoOriginal ||
      ''
    );

  const texto =
    normalizarTexto_(
      textoOriginalStr
    );

  const iso =
    textoOriginalStr.match(
      /\b(20\d{2})-(0[1-9]|1[0-2])\b/
    );

  if (iso) {
    return (
      iso[1] +
      '-' +
      iso[2]
    );
  }

  const br =
    textoOriginalStr.match(
      /\b(0?[1-9]|1[0-2])[\/-](20\d{2})\b/
    );

  if (br) {
    return (
      br[2] +
      '-' +
      String(
        Number(
          br[1]
        )
      ).padStart(
        2,
        '0'
      )
    );
  }

  const base =
    agora instanceof Date
      ? agora
      : new Date();

  if (
    /\b(?:mes passado|mes anterior)\b/.test(
      texto
    )
  ) {
    return competenciaDataRC3F2_(
      new Date(
        base.getFullYear(),
        base.getMonth() - 1,
        1,
        12,
        0,
        0
      )
    );
  }

  if (
    /\b(?:proximo mes|mes seguinte)\b/.test(
      texto
    )
  ) {
    return competenciaDataRC3F2_(
      new Date(
        base.getFullYear(),
        base.getMonth() + 1,
        1,
        12,
        0,
        0
      )
    );
  }

  if (
    /\b(?:este mes|deste mes|mes atual)\b/.test(
      texto
    )
  ) {
    return competenciaDataRC3F2_(
      base
    );
  }

  const meses = {
    janeiro: 1,
    jan: 1,
    fevereiro: 2,
    fev: 2,
    marco: 3,
    mar: 3,
    abril: 4,
    abr: 4,
    maio: 5,
    mai: 5,
    junho: 6,
    jun: 6,
    julho: 7,
    jul: 7,
    agosto: 8,
    ago: 8,
    setembro: 9,
    set: 9,
    outubro: 10,
    out: 10,
    novembro: 11,
    nov: 11,
    dezembro: 12,
    dez: 12
  };

  const nomesMes =
    Object.keys(
      meses
    );

  for (
    let i = 0;
    i < nomesMes.length;
    i++
  ) {
    const nome =
      nomesMes[i];

    const regex =
      new RegExp(
        '\\b' +
        nome +
        '(?:\\s+(?:de\\s+)?)?(20\\d{2})?\\b'
      );

    const match =
      texto.match(
        regex
      );

    if (match) {
      const ano =
        match[1]
          ? Number(
              match[1]
            )
          : base.getFullYear();

      return (
        String(
          ano
        ) +
        '-' +
        String(
          meses[
            nome
          ]
        ).padStart(
          2,
          '0'
        )
      );
    }
  }

  if (
    /^\d{4}-\d{2}$/.test(
      informada
    )
  ) {
    return informada;
  }

  return (
    usarAtualComoPadrao
      ? competenciaDataRC3F2_(
          base
        )
      : ''
  );
}

function competenciaDataRC3F2_(
  data
) {
  return Utilities
    .formatDate(
      data,
      FINANCE_AI.TIMEZONE,
      'yyyy-MM'
    );
}

function statusConsultaFaturaRC3F2_(
  item,
  agora
) {
  const saldo =
    Number(
      item.saldo ||
      0
    );

  if (
    saldo <=
    0.005
  ) {
    return 'Paga';
  }

  const hoje =
    Utilities.formatDate(
      agora instanceof Date
        ? agora
        : new Date(),
      FINANCE_AI.TIMEZONE,
      'yyyy-MM-dd'
    );

  if (
    item.vencimento &&
    String(
      item.vencimento
    ) <
    hoje
  ) {
    return 'Vencida';
  }

  return 'Em aberto';
}

function consultarFaturasDadosRC3F2_(
  faturas,
  consulta,
  agora
) {
  const dados =
    (faturas || [])
      .map(item => ({
        cartao:
          String(
            item.cartao ||
            ''
          ),
        competencia:
          normalizarCompetenciaFaturaRC3F32_(
            item.competencia
          ),
        vencimento:
          String(
            item.vencimento ||
            ''
          ),
        previsto:
          Number(
            item.previsto ||
            0
          ),
        pago:
          Number(
            item.pago ||
            0
          ),
        saldo:
          Number(
            item.saldo ||
            0
          ),
        status:
          statusConsultaFaturaRC3F2_(
            item,
            agora
          ),
        lancamentos:
          Number(
            item.lancamentos ||
            0
          ),
        ultimoPagamento:
          String(
            item.ultimoPagamento ||
            ''
          )
      }));

  const tipo =
    String(
      consulta.tipo ||
      'ResumoCompetencia'
    );

  const cartao =
    normalizarTexto_(
      consulta.cartao ||
      ''
    );

  const competencia =
    String(
      consulta.competencia ||
      ''
    );

  const porCartao =
    cartao
      ? dados.filter(item =>
          normalizarTexto_(
            item.cartao
          ) ===
          cartao
        )
      : dados.slice();

  if (
    cartao &&
    !porCartao.length
  ) {
    return {
      ok: true,
      tipo:
        tipo,
      motivo:
        'cartao-sem-fatura',
      consulta:
        consulta,
      faturas: [],
      total:
        0
    };
  }

  if (
    tipo ===
    'Abertas'
  ) {
    const abertas =
      porCartao
        .filter(item =>
          item.saldo >
          0.005
        )
        .sort(
          ordenarFaturaPorVencimentoRC3F2_
        );

    return {
      ok: true,
      tipo:
        tipo,
      consulta:
        consulta,
      faturas:
        abertas,
      total:
        somaSaldoFaturasRC3F2_(
          abertas
        )
    };
  }

  if (
    tipo ===
    'TotalEmAberto'
  ) {
    const abertas =
      porCartao
        .filter(item =>
          item.saldo >
          0.005
        )
        .sort(
          ordenarFaturaPorVencimentoRC3F2_
        );

    return {
      ok: true,
      tipo:
        tipo,
      consulta:
        consulta,
      faturas:
        abertas,
      total:
        somaSaldoFaturasRC3F2_(
          abertas
        )
    };
  }

  if (
    tipo ===
    'Proxima'
  ) {
    const hoje =
      Utilities.formatDate(
        agora instanceof Date
          ? agora
          : new Date(),
        FINANCE_AI.TIMEZONE,
        'yyyy-MM-dd'
      );

    const futuras =
      porCartao
        .filter(item =>
          item.saldo >
            0.005 &&
          item.vencimento &&
          item.vencimento >=
            hoje
        )
        .sort(
          ordenarFaturaPorVencimentoRC3F2_
        );

    return {
      ok: true,
      tipo:
        tipo,
      consulta:
        consulta,
      faturas:
        futuras.length
          ? [
              futuras[0]
            ]
          : [],
      total:
        futuras.length
          ? Number(
              futuras[0].saldo ||
              0
            )
          : 0
    };
  }

  const filtradas =
    porCartao
      .filter(item =>
        !competencia ||
        item.competencia ===
          competencia
      )
      .sort(
        ordenarFaturaPorCartaoRC3F2_
      );

  return {
    ok: true,
    tipo:
      tipo,
    consulta:
      consulta,
    faturas:
      filtradas,
    total:
      somaSaldoFaturasRC3F2_(
        filtradas
      )
  };
}

function ordenarFaturaPorVencimentoRC3F2_(
  a,
  b
) {
  return String(
    a.vencimento ||
    '9999-12-31'
  ).localeCompare(
    String(
      b.vencimento ||
      '9999-12-31'
    )
  );
}

function ordenarFaturaPorCartaoRC3F2_(
  a,
  b
) {
  return String(
    a.cartao ||
    ''
  ).localeCompare(
    String(
      b.cartao ||
      ''
    )
  );
}

function somaSaldoFaturasRC3F2_(
  faturas
) {
  return Math.round(
    (faturas || [])
      .reduce(
        (total, item) =>
          total +
          Number(
            item.saldo ||
            0
          ),
        0
      ) *
      100
  ) /
  100;
}

function moedaConsultaFaturaRC3F2_(
  valor
) {
  return Number(
    valor ||
    0
  ).toLocaleString(
    'pt-BR',
    {
      style:
        'currency',
      currency:
        'BRL'
    }
  );
}

function dataConsultaFaturaRC3F2_(
  iso
) {
  const texto =
    String(
      iso ||
      ''
    );

  const match =
    texto.match(
      /^(\d{4})-(\d{2})-(\d{2})$/
    );

  if (!match) {
    return '';
  }

  return (
    match[3] +
    '/' +
    match[2] +
    '/' +
    match[1]
  );
}

function nomeCompetenciaConsultaFaturaRC3F2_(
  competencia
) {
  const match =
    String(
      competencia ||
      ''
    ).match(
      /^(\d{4})-(\d{2})$/
    );

  if (!match) {
    return (
      competencia ||
      ''
    );
  }

  const nomes = [
    'janeiro',
    'fevereiro',
    'março',
    'abril',
    'maio',
    'junho',
    'julho',
    'agosto',
    'setembro',
    'outubro',
    'novembro',
    'dezembro'
  ];

  const indice =
    Number(
      match[2]
    ) -
    1;

  return (
    nomes[
      indice
    ] +
    '/' +
    match[1]
  );
}

function blocoResumoFaturaRC3F2_(
  item
) {
  const titulo =
    item.cartao +
    (
      item.competencia
        ? ' — ' +
          nomeCompetenciaConsultaFaturaRC3F2_(
            item.competencia
          )
        : ''
    );

  const linhas = [
    titulo,
    'Valor: ' +
      moedaConsultaFaturaRC3F2_(
        item.previsto
      ),
    'Vencimento: ' +
      (
        dataConsultaFaturaRC3F2_(
          item.vencimento
        ) ||
        'Não informado'
      ),
    'Status: ' +
      item.status,
    'Saldo a pagar: ' +
      moedaConsultaFaturaRC3F2_(
        item.saldo
      ),
    'Lançamentos: ' +
      String(
        item.lancamentos ||
        0
      )
  ];

  if (
    item.status ===
      'Paga' &&
    item.ultimoPagamento
  ) {
    linhas.splice(
      4,
      0,
      'Pagamento: ' +
        dataConsultaFaturaRC3F2_(
          item.ultimoPagamento
        )
    );
  }

  return linhas.join(
    '\n'
  );
}


function obterItensFaturaRC3F3_(
  cartao,
  competencia
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (
    !sheet ||
    sheet.getLastRow() <
      2
  ) {
    return [];
  }

  const rows =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        16
      )
      .getValues();

  return mapearItensFaturaLinhasRC3F3_(
    rows,
    cartao,
    competencia
  );
}

function mapearItensFaturaLinhasRC3F3_(
  rows,
  cartao,
  competencia
) {
  const cartaoNorm =
    normalizarTexto_(
      cartao ||
      ''
    );

  const competenciaAlvo =
    String(
      competencia ||
      ''
    ).trim();

  return (
    Array.isArray(
      rows
    )
      ? rows
      : []
  )
    .filter(row => {
      const dataFinanceira =
        row[1] instanceof Date
          ? row[1]
          : null;

      const meio =
        normalizarTexto_(
          row[7] ||
          ''
        );

      const cartaoLinha =
        normalizarTexto_(
          row[8] ||
          ''
        );

      if (
        !dataFinanceira ||
        meio !==
          'credito' ||
        cartaoLinha !==
          cartaoNorm
      ) {
        return false;
      }

      const competenciaLinha =
        Utilities.formatDate(
          dataFinanceira,
          FINANCE_AI.TIMEZONE,
          'yyyy-MM'
        );

      return (
        competenciaLinha ===
        competenciaAlvo
      );
    })
    .map(row => {
      const dataFinanceira =
        row[1];

      const dataCompra =
        row[15] instanceof Date
          ? row[15]
          : dataFinanceira;

      const totalParcelas =
        Math.max(
          1,
          Number(
            row[9] ||
            1
          )
        );

      const parcelaAtual =
        Math.max(
          1,
          Number(
            row[13] ||
            1
          )
        );

      return {
        id:
          String(
            row[0] ||
            ''
          ),
        data:
          Utilities.formatDate(
            dataCompra,
            FINANCE_AI.TIMEZONE,
            'yyyy-MM-dd'
          ),
        dataFinanceira:
          Utilities.formatDate(
            dataFinanceira,
            FINANCE_AI.TIMEZONE,
            'yyyy-MM-dd'
          ),
        descricao:
          String(
            row[3] ||
            ''
          ),
        categoria:
          String(
            row[4] ||
            ''
          ),
        valor:
          Number(
            row[5] ||
            0
          ),
        cartao:
          String(
            row[8] ||
            ''
          ),
        parcelaAtual:
          parcelaAtual,
        parcelas:
          totalParcelas,
        grupoParcelamento:
          String(
            row[14] ||
            ''
          )
      };
    })
    .sort(
      (a, b) => {
        const porData =
          String(
            a.data
          ).localeCompare(
            String(
              b.data
            )
          );

        if (
          porData !==
          0
        ) {
          return porData;
        }

        return String(
          a.descricao ||
          ''
        ).localeCompare(
          String(
            b.descricao ||
            ''
          )
        );
      }
    );
}

function linhaItemFaturaRC3F3_(
  item,
  indice
) {
  const detalhes = [];

  if (
    item.categoria
  ) {
    detalhes.push(
      item.categoria
    );
  }

  if (
    Number(
      item.parcelas ||
      1
    ) >
      1
  ) {
    detalhes.push(
      'Parcela ' +
      String(
        item.parcelaAtual ||
        1
      ) +
      '/' +
      String(
        item.parcelas
      )
    );
  }

  return (
    String(
      indice +
      1
    ) +
    '. ' +
    dataConsultaFaturaRC3F2_(
      item.data
    ) +
    ' — ' +
    (
      item.descricao ||
      'Sem descrição'
    ) +
    '\n   ' +
    moedaConsultaFaturaRC3F2_(
      item.valor
    ) +
    (
      detalhes.length
        ? ' · ' +
          detalhes.join(
            ' · '
          )
        : ''
    )
  );
}

function montarRespostaConsultaFaturasRC3F2_(
  resultado
) {
  const tipo =
    resultado.tipo;

  const faturas =
    resultado.faturas ||
    [];

  const consulta =
    resultado.consulta ||
    {};

  if (
    tipo ===
      'Itens'
  ) {
    if (
      resultado.precisaCartao
    ) {
      return (
        'Encontrei mais de uma fatura para essa competência. Informe qual cartão deseja consultar.'
      );
    }

    if (
      !faturas.length
    ) {
      return (
        'Não encontrei uma fatura correspondente para consultar os itens.'
      );
    }

    const alvo =
      faturas[0];

    const itens =
      resultado.itens ||
      [];

    const titulo =
      'Fatura ' +
      alvo.cartao +
      ' — ' +
      nomeCompetenciaConsultaFaturaRC3F2_(
        alvo.competencia
      );

    if (
      !itens.length
    ) {
      return (
        titulo +
        '\n\n' +
        'Não encontrei lançamentos de crédito vinculados a essa fatura.'
      );
    }

    const diferenca =
      Math.abs(
        Number(
          resultado.totalItens ||
          0
        ) -
        Number(
          alvo.previsto ||
          0
        )
      );

    const resumo = [
      'Resumo'
    ];

    if (
      diferenca <=
      0.005
    ) {
      resumo.push(
        'Total: ' +
        moedaConsultaFaturaRC3F2_(
          alvo.previsto
        )
      );
    } else {
      resumo.push(
        'Total da fatura: ' +
        moedaConsultaFaturaRC3F2_(
          alvo.previsto
        )
      );

      resumo.push(
        'Total dos itens: ' +
        moedaConsultaFaturaRC3F2_(
          resultado.totalItens
        )
      );
    }

    resumo.push(
      'Vencimento: ' +
      (
        dataConsultaFaturaRC3F2_(
          alvo.vencimento
        ) ||
        'Não informado'
      )
    );

    resumo.push(
      'Status: ' +
      alvo.status
    );

    if (
      Number(
        alvo.saldo ||
        0
      ) >
      0.005
    ) {
      resumo.push(
        'Saldo a pagar: ' +
        moedaConsultaFaturaRC3F2_(
          alvo.saldo
        )
      );
    }

    if (
      alvo.status ===
        'Paga' &&
      alvo.ultimoPagamento
    ) {
      resumo.push(
        'Pagamento: ' +
        dataConsultaFaturaRC3F2_(
          alvo.ultimoPagamento
        )
      );
    }

    resumo.push(
      'Lançamentos: ' +
      String(
        itens.length
      )
    );

    return (
      titulo +
      '\n\n' +
      itens
        .map(
          (
            item,
            index
          ) =>
            linhaItemFaturaRC3F3_(
              item,
              index
            )
        )
        .join(
          '\n\n'
        ) +
      '\n\n' +
      resumo.join(
        '\n'
      )
    );
  }

  if (
    tipo ===
      'TotalEmAberto'
  ) {
    if (
      !faturas.length
    ) {
      return (
        'Não há faturas em aberto no momento.'
      );
    }

    return (
      'Total em faturas abertas: ' +
      moedaConsultaFaturaRC3F2_(
        resultado.total
      ) +
      '\n\n' +
      faturas
        .map(item =>
          item.cartao +
          ' — ' +
          nomeCompetenciaConsultaFaturaRC3F2_(
            item.competencia
          ) +
          '\n' +
          'Saldo: ' +
          moedaConsultaFaturaRC3F2_(
            item.saldo
          ) +
          ' · ' +
          item.status +
          ' · vence ' +
          (
            dataConsultaFaturaRC3F2_(
              item.vencimento
            ) ||
            'não informado'
          )
        )
        .join(
          '\n\n'
        )
    );
  }

  if (
    tipo ===
      'Abertas'
  ) {
    if (
      !faturas.length
    ) {
      return (
        'Não há faturas em aberto no momento.'
      );
    }

    return (
      'Faturas em aberto\n\n' +
      faturas
        .map(item =>
          blocoResumoFaturaRC3F2_(
            item
          )
        )
        .join(
          '\n\n'
        ) +
      '\n\nTotal a pagar: ' +
      moedaConsultaFaturaRC3F2_(
        resultado.total
      )
    );
  }

  if (
    tipo ===
      'Proxima'
  ) {
    if (
      !faturas.length
    ) {
      return (
        'Não encontrei uma fatura futura em aberto.'
      );
    }

    return (
      'Próxima fatura\n\n' +
      blocoResumoFaturaRC3F2_(
        faturas[0]
      )
    );
  }

  if (
    !faturas.length
  ) {
    const partes = [];

    if (
      consulta.cartao
    ) {
      partes.push(
        'cartão ' +
        consulta.cartao
      );
    }

    if (
      consulta.competencia
    ) {
      partes.push(
        nomeCompetenciaConsultaFaturaRC3F2_(
          consulta.competencia
        )
      );
    }

    return (
      'Não encontrei fatura' +
      (
        partes.length
          ? ' para ' +
            partes.join(
              ' · '
            )
          : ''
      ) +
      '.'
    );
  }

  const tituloCompetencia =
    consulta.competencia
      ? nomeCompetenciaConsultaFaturaRC3F2_(
          consulta.competencia
        )
      : '';

  if (
    faturas.length ===
    1
  ) {
    const item =
      faturas[0];

    return (
      'Fatura ' +
      item.cartao +
      (
        tituloCompetencia
          ? ' — ' +
            tituloCompetencia
          : (
              item.competencia
                ? ' — ' +
                  nomeCompetenciaConsultaFaturaRC3F2_(
                    item.competencia
                  )
                : ''
            )
      ) +
      '\n\n' +
      blocoResumoFaturaRC3F2_(
        item
      )
        .split(
          '\n'
        )
        .slice(
          1
        )
        .join(
          '\n'
        )
    );
  }

  return (
    (
      tituloCompetencia
        ? 'Faturas de ' +
          tituloCompetencia
        : 'Faturas encontradas'
    ) +
    '\n\n' +
    faturas
      .map(item =>
        blocoResumoFaturaRC3F2_(
          item
        )
      )
      .join(
        '\n\n'
      ) +
    '\n\nTotal a pagar: ' +
    moedaConsultaFaturaRC3F2_(
      resultado.total
    )
  );
}



function testarLeituraConsultaFaturasRC3F2(silencioso) {
  const agora =
    new Date(
      2026,
      9,
      5,
      12,
      0,
      0
    );

  const dados = [
    {
      cartao: 'Carrefour',
      competencia: '2026-10',
      vencimento: '2026-10-20',
      previsto: 631.78,
      pago: 0,
      saldo: 631.78,
      status: 'Em aberto',
      lancamentos: 8,
      ultimoPagamento: ''
    },
    {
      cartao: 'Nubank',
      competencia: '2026-10',
      vencimento: '2026-10-20',
      previsto: 245.90,
      pago: 0,
      saldo: 245.90,
      status: 'Em aberto',
      lancamentos: 4,
      ultimoPagamento: ''
    },
    {
      cartao: 'Carrefour',
      competencia: '2026-09',
      vencimento: '2026-09-20',
      previsto: 500,
      pago: 500,
      saldo: 0,
      status: 'Paga',
      lancamentos: 6,
      ultimoPagamento: '2026-09-18'
    },
    {
      cartao: 'Carrefour',
      competencia: '2026-08',
      vencimento: '2026-08-20',
      previsto: 100,
      pago: 20,
      saldo: 80,
      status: 'Parcial',
      lancamentos: 2,
      ultimoPagamento: '2026-08-18'
    },
    {
      cartao: 'Nubank',
      competencia: '2026-11',
      vencimento: '2026-11-20',
      previsto: 300,
      pago: 0,
      saldo: 300,
      status: 'Em aberto',
      lancamentos: 3,
      ultimoPagamento: ''
    }
  ];

  const testes = [];

  const adicionar =
    (
      id,
      condicao,
      detalhe
    ) => {
      testes.push({
        id:
          id,
        ok:
          Boolean(
            condicao
          ),
        detalhe:
          detalhe
      });
    };

  const competenciaAtual =
    resolverCompetenciaConsultaFaturaRC3F2_(
      {},
      'qual minha fatura deste mes?',
      agora,
      true
    );

  adicionar(
    'FAT-F2-01',
    competenciaAtual ===
      '2026-10',
    'competencia atual'
  );

  const outubroTexto =
    resolverCompetenciaConsultaFaturaRC3F2_(
      {},
      'fatura de outubro de 2026',
      agora,
      true
    );

  adicionar(
    'FAT-F2-02',
    outubroTexto ===
      '2026-10',
    'mes por extenso'
  );

  const cartao =
    resolverCartaoConsultaFaturaRC3F2_(
      {},
      'qual a fatura do Carrefour?',
      dados
    );

  adicionar(
    'FAT-F2-03',
    cartao ===
      'Carrefour',
    'cartao pelo texto'
  );

  const resumo =
    consultarFaturasDadosRC3F2_(
      dados,
      {
        tipo:
          'ResumoCompetencia',
        cartao:
          'Carrefour',
        competencia:
          '2026-10'
      },
      agora
    );

  adicionar(
    'FAT-F2-04',
    resumo.faturas.length ===
      1 &&
    Math.abs(
      resumo.faturas[0].saldo -
      631.78
    ) <
      0.001,
    'resumo cartao/competencia'
  );

  const multiplas =
    consultarFaturasDadosRC3F2_(
      dados,
      {
        tipo:
          'ResumoCompetencia',
        cartao:
          '',
        competencia:
          '2026-10'
      },
      agora
    );

  adicionar(
    'FAT-F2-05',
    multiplas.faturas.length ===
      2,
    'multiplos cartoes na competencia'
  );

  const abertas =
    consultarFaturasDadosRC3F2_(
      dados,
      {
        tipo:
          'Abertas',
        cartao:
          '',
        competencia:
          ''
      },
      agora
    );

  adicionar(
    'FAT-F2-06',
    abertas.faturas.length ===
      4,
    'faturas com saldo pendente'
  );

  adicionar(
    'FAT-F2-07',
    Math.abs(
      abertas.total -
      1257.68
    ) <
      0.001,
    'total em aberto'
  );

  const proxima =
    consultarFaturasDadosRC3F2_(
      dados,
      {
        tipo:
          'Proxima',
        cartao:
          'Carrefour',
        competencia:
          ''
      },
      agora
    );

  adicionar(
    'FAT-F2-08',
    proxima.faturas.length ===
      1 &&
    proxima.faturas[0].competencia ===
      '2026-10',
    'proxima fatura'
  );

  adicionar(
    'FAT-F2-09',
    statusConsultaFaturaRC3F2_(
      dados[2],
      agora
    ) ===
      'Paga',
    'status paga'
  );

  adicionar(
    'FAT-F2-10',
    statusConsultaFaturaRC3F2_(
      dados[3],
      agora
    ) ===
      'Vencida',
    'saldo antigo vira vencida; parcial nao e exposto'
  );

  const inexistente =
    consultarFaturasDadosRC3F2_(
      dados,
      {
        tipo:
          'ResumoCompetencia',
        cartao:
          'Cartao inexistente',
        competencia:
          '2026-10'
      },
      agora
    );

  adicionar(
    'FAT-F2-11',
    inexistente.faturas.length ===
      0 &&
    inexistente.motivo ===
      'cartao-sem-fatura',
    'cartao inexistente'
  );

  const semCompetencia =
    consultarFaturasDadosRC3F2_(
      dados,
      {
        tipo:
          'ResumoCompetencia',
        cartao:
          'Carrefour',
        competencia:
          '2027-01'
      },
      agora
    );

  adicionar(
    'FAT-F2-12',
    semCompetencia.faturas.length ===
      0,
    'competencia sem fatura'
  );

  const aprovados =
    testes.filter(
      item =>
        item.ok
    ).length;

  const falhas =
    testes.filter(
      item =>
        !item.ok
    );

  const detalhes =
    falhas.length
      ? '\n\nFalhas:\n' +
        falhas
          .map(item =>
            item.id +
            ' - ' +
            item.detalhe
          )
          .join(
            '\n'
          )
      : '';

  if (!silencioso) SpreadsheetApp
    .getUi()
    .alert(
      'v1.2.5 — Leitura de faturas',
      aprovados +
        '/' +
        testes.length +
        ' testes aprovados.' +
        detalhes,
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return {
    ok:
      aprovados ===
      testes.length,
    aprovados:
      aprovados,
    total:
      testes.length,
    falhas:
      falhas,
    testes:
      testes
  };
}


function testarItensConsultaFaturasRC3F3(silencioso) {
  const data =
    (
      ano,
      mes,
      dia
    ) =>
      new Date(
        ano,
        mes - 1,
        dia,
        12,
        0,
        0
      );

  const linha =
    (
      id,
      dataFinanceira,
      descricao,
      categoria,
      valor,
      meio,
      cartao,
      parcelas,
      parcelaAtual,
      grupo,
      dataCompra
    ) => [
      id,
      dataFinanceira,
      'Despesa',
      descricao,
      categoria,
      valor,
      'Santander',
      meio,
      cartao,
      parcelas,
      '',
      '',
      new Date(),
      parcelaAtual,
      grupo,
      dataCompra
    ];

  const rows = [
    linha(
      '1',
      data(2026, 10, 20),
      'SoundCloud',
      'Assinaturas',
      28.99,
      'Credito',
      'Carrefour',
      1,
      1,
      '',
      data(2026, 10, 3)
    ),
    linha(
      '2',
      data(2026, 10, 20),
      'Bebidas',
      'Alimentacao',
      57.91,
      'Credito',
      'Carrefour',
      1,
      1,
      '',
      data(2026, 10, 5)
    ),
    linha(
      '3',
      data(2026, 10, 20),
      'Outras despesas (1/10)',
      'Outros',
      70,
      'Credito',
      'Carrefour',
      10,
      1,
      'grp-1',
      data(2026, 10, 10)
    ),
    linha(
      '4',
      data(2026, 11, 20),
      'Outras despesas (2/10)',
      'Outros',
      70,
      'Credito',
      'Carrefour',
      10,
      2,
      'grp-1',
      data(2026, 10, 10)
    ),
    linha(
      '5',
      data(2026, 10, 20),
      'Compra Nubank',
      'Outros',
      40,
      'Credito',
      'Nubank',
      1,
      1,
      '',
      data(2026, 10, 4)
    ),
    linha(
      '6',
      data(2026, 10, 9),
      'Pix',
      'Outros',
      15,
      'Pix',
      '',
      1,
      1,
      '',
      data(2026, 10, 9)
    ),
    linha(
      '7',
      data(2026, 10, 20),
      'Legado sem data compra',
      'Outros',
      0.90,
      'Credito',
      'Carrefour',
      1,
      1,
      '',
      ''
    )
  ];

  const itens =
    mapearItensFaturaLinhasRC3F3_(
      rows,
      'Carrefour',
      '2026-10'
    );

  const testes = [];

  const add =
    (
      id,
      condicao,
      detalhe
    ) => {
      testes.push({
        id:
          id,
        ok:
          Boolean(
            condicao
          ),
        detalhe:
          detalhe
      });
    };

  add(
    'FAT-F3-01',
    itens.length ===
      4,
    'somente itens do cartao/competencia'
  );

  add(
    'FAT-F3-02',
    itens.every(
      item =>
        item.cartao ===
        'Carrefour'
    ),
    'ignora outro cartao'
  );

  add(
    'FAT-F3-03',
    !itens.some(
      item =>
        item.id ===
        '4'
    ),
    'ignora outra competencia'
  );

  add(
    'FAT-F3-04',
    !itens.some(
      item =>
        item.id ===
        '6'
    ),
    'ignora meio que nao e Credito'
  );

  const soundcloud =
    itens.find(
      item =>
        item.id ===
        '1'
    );

  add(
    'FAT-F3-05',
    soundcloud &&
    soundcloud.data ===
      '2026-10-03',
    'usa data original da compra'
  );

  const parcelada =
    itens.find(
      item =>
        item.id ===
        '3'
    );

  add(
    'FAT-F3-06',
    parcelada &&
    parcelada.parcelaAtual ===
      1 &&
    parcelada.parcelas ===
      10,
    'preserva parcela atual/total'
  );

  const legado =
    itens.find(
      item =>
        item.id ===
        '7'
    );

  add(
    'FAT-F3-07',
    legado &&
    legado.data ===
      '2026-10-20',
    'fallback para data financeira se data da compra estiver vazia'
  );

  add(
    'FAT-F3-08',
    itens[0] &&
    itens[0].id ===
      '1' &&
    itens[1] &&
    itens[1].id ===
      '2',
    'ordena por data original'
  );

  const total =
    Math.round(
      itens.reduce(
        (soma, item) =>
          soma +
          Number(
            item.valor ||
            0
          ),
        0
      ) *
      100
    ) /
    100;

  add(
    'FAT-F3-09',
    Math.abs(
      total -
      157.80
    ) <
      0.001,
    'soma dos itens'
  );

  const textoParcela =
    linhaItemFaturaRC3F3_(
      parcelada,
      2
    );

  add(
    'FAT-F3-10',
    textoParcela.includes(
      'Parcela 1/10'
    ),
    'formata parcela'
  );

  const consultaItens =
    montarConsultaFaturaRC3F2_(
      {},
      'o que tem na fatura do Carrefour de outubro de 2026?',
      [],
      data(2026, 10, 5)
    );

  add(
    'FAT-F3-11',
    consultaItens.tipo ===
      'Itens',
    'o que tem na fatura -> Itens'
  );

  const resposta =
    montarRespostaConsultaFaturasRC3F2_({
      ok: true,
      tipo: 'Itens',
      consulta: {
        cartao:
          'Carrefour',
        competencia:
          '2026-10'
      },
      faturas: [
        {
          cartao:
            'Carrefour',
          competencia:
            '2026-10',
          vencimento:
            '2026-10-20',
          previsto:
            157.80,
          saldo:
            157.80,
          status:
            'Em aberto',
          lancamentos:
            4
        }
      ],
      itens:
        itens,
      totalItens:
        total
    });

  add(
    'FAT-F3-12',
    resposta.includes(
      '03/10/2026'
    ) &&
    resposta.includes(
      'Resumo'
    ) &&
    resposta.includes(
      'Total: R$'
    ) &&
    resposta.includes(
      'Lançamentos: 4'
    ),
    'resposta final inclui data e totais'
  );

  const cartaoCanonico =
    resolverCartaoConsultaFaturaRC3F2_(
      {
        cartaoFatura:
          'Carrefour de outubro de 2026'
      },
      'mostre os itens da fatura do Carrefour de outubro de 2026',
      [
        {
          cartao:
            'Carrefour'
        },
        {
          cartao:
            'Nubank'
        }
      ]
    );

  add(
    'FAT-F3-13',
    cartaoCanonico ===
      'Carrefour',
    'normaliza cartao retornado com texto extra'
  );

  const competenciaExplicita =
    resolverCompetenciaConsultaFaturaRC3F2_(
      {
        competenciaConsultaFatura:
          '2026-09'
      },
      'mostre os itens da fatura do Carrefour de outubro de 2026',
      data(2026, 9, 23),
      true
    );

  add(
    'FAT-F3-14',
    competenciaExplicita ===
      '2026-10',
    'mes explicito no texto tem prioridade sobre o parser'
  );

  add(
    'FAT-F3-15',
    normalizarCompetenciaFaturaRC3F32_(
      data(2026, 10, 1)
    ) ===
      '2026-10',
    'competencia em Date do Google Sheets'
  );

  add(
    'FAT-F3-16',
    normalizarCompetenciaFaturaRC3F32_(
      '2026-10'
    ) ===
      '2026-10',
    'competencia textual preservada'
  );

  const aprovados =
    testes.filter(
      item =>
        item.ok
    ).length;

  const falhas =
    testes.filter(
      item =>
        !item.ok
    );

  const detalhes =
    falhas.length
      ? '\n\nFalhas:\n' +
        falhas
          .map(item =>
            item.id +
            ' - ' +
            item.detalhe
          )
          .join(
            '\n'
          )
      : '';

  if (!silencioso) SpreadsheetApp
    .getUi()
    .alert(
      'v1.2.5 — Itens de fatura',
      aprovados +
        '/' +
        testes.length +
        ' testes aprovados.' +
        detalhes,
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return {
    ok:
      aprovados ===
      testes.length,
    aprovados:
      aprovados,
    total:
      testes.length,
    falhas:
      falhas,
    testes:
      testes
  };
}


function testarAcabamentoFaturasRC3F4(silencioso) {
  const testes = [];

  const add =
    (
      id,
      condicao,
      detalhe
    ) => {
      testes.push({
        id: id,
        ok: Boolean(
          condicao
        ),
        detalhe: detalhe
      });
    };

  const itemParcelado = {
    data: '2026-10-10',
    descricao:
      'Teste Parcelado RC3 QA (2/10)',
    valor: 70,
    categoria:
      'Compras',
    parcelaAtual: 2,
    parcelas: 10
  };

  const linha =
    linhaItemFaturaRC3F3_(
      itemParcelado,
      0
    );

  add(
    'FAT-F4-01',
    linha.includes(
      '\n   R$'
    ),
    'valor do item fica na segunda linha com recuo'
  );

  add(
    'FAT-F4-02',
    linha.includes(
      'Parcela 2/10'
    ),
    'parcela permanece visivel'
  );

  add(
    'FAT-F4-03',
    nomeCompetenciaConsultaFaturaRC3F2_(
      '2026-03'
    ) ===
      'março/2026',
    'mes marco usa acento'
  );

  const resumoAberta =
    blocoResumoFaturaRC3F2_({
      cartao:
        'Carrefour',
      competencia:
        '2026-10',
      vencimento:
        '2026-10-20',
      previsto:
        105,
      saldo:
        105,
      status:
        'Em aberto',
      lancamentos:
        2
    });

  add(
    'FAT-F4-04',
    resumoAberta.startsWith(
      'Carrefour — outubro/2026'
    ),
    'resumo identifica a competencia'
  );

  add(
    'FAT-F4-05',
    resumoAberta.includes(
      'Lançamentos: 2'
    ),
    'rotulo Lancamentos usa acento'
  );

  const respostaItens =
    montarRespostaConsultaFaturasRC3F2_({
      ok: true,
      tipo:
        'Itens',
      consulta: {
        cartao:
          'Carrefour',
        competencia:
          '2026-11'
      },
      faturas: [
        {
          cartao:
            'Carrefour',
          competencia:
            '2026-11',
          vencimento:
            '2026-11-20',
          previsto:
            105,
          saldo:
            105,
          status:
            'Em aberto',
          lancamentos:
            2
        }
      ],
      itens: [
        itemParcelado,
        {
          data:
            '2026-10-12',
          descricao:
            'Compra Pós Fechamento RC3 QA',
          valor:
            35,
          categoria:
            'Compras',
          parcelaAtual:
            1,
          parcelas:
            1
        }
      ],
      totalItens:
        105
    });

  add(
    'FAT-F4-06',
    respostaItens.includes(
      '\n\nResumo\n'
    ),
    'itens possuem bloco Resumo'
  );

  add(
    'FAT-F4-07',
    respostaItens.includes(
      'Total: R$'
    ) &&
    !respostaItens.includes(
      'Total dos itens:'
    ),
    'total igual nao e duplicado'
  );

  add(
    'FAT-F4-08',
    respostaItens.includes(
      'Saldo a pagar:'
    ),
    'resumo mostra saldo quando pendente'
  );

  const divergente =
    montarRespostaConsultaFaturasRC3F2_({
      ok: true,
      tipo:
        'Itens',
      consulta: {},
      faturas: [
        {
          cartao:
            'Carrefour',
          competencia:
            '2026-11',
          vencimento:
            '2026-11-20',
          previsto:
            110,
          saldo:
            110,
          status:
            'Em aberto',
          lancamentos:
            2
        }
      ],
      itens: [
        itemParcelado
      ],
      totalItens:
        70
    });

  add(
    'FAT-F4-09',
    divergente.includes(
      'Total da fatura:'
    ) &&
    divergente.includes(
      'Total dos itens:'
    ),
    'divergencia de totais continua explicita'
  );

  const abertas =
    montarRespostaConsultaFaturasRC3F2_({
      ok: true,
      tipo:
        'Abertas',
      consulta: {},
      faturas: [
        {
          cartao:
            'Carrefour',
          competencia:
            '2026-09',
          vencimento:
            '2026-09-20',
          previsto:
            137.80,
          saldo:
            137.80,
          status:
            'Vencida',
          lancamentos:
            2
        },
        {
          cartao:
            'Carrefour',
          competencia:
            '2026-10',
          vencimento:
            '2026-10-20',
          previsto:
            156.90,
          saldo:
            156.90,
          status:
            'Em aberto',
          lancamentos:
            3
        }
      ],
      total:
        294.70
    });

  add(
    'FAT-F4-10',
    abertas.includes(
      'Carrefour — setembro/2026'
    ) &&
    abertas.includes(
      'Carrefour — outubro/2026'
    ),
    'lista aberta diferencia competencias'
  );

  const proxima =
    montarRespostaConsultaFaturasRC3F2_({
      ok: true,
      tipo:
        'Proxima',
      consulta: {},
      faturas: [
        {
          cartao:
            'Carrefour',
          competencia:
            '2026-10',
          vencimento:
            '2026-10-20',
          previsto:
            156.90,
          saldo:
            156.90,
          status:
            'Em aberto',
          lancamentos:
            3
        }
      ]
    });

  add(
    'FAT-F4-11',
    proxima.startsWith(
      'Próxima fatura'
    ),
    'Proxima usa acento'
  );

  const inexistente =
    montarRespostaConsultaFaturasRC3F2_({
      ok: true,
      tipo:
        'ResumoCompetencia',
      consulta: {
        cartao:
          'Carrefour',
        competencia:
          '2026-12'
      },
      faturas: []
    });

  add(
    'FAT-F4-12',
    inexistente.includes(
      'Não encontrei'
    ) &&
    inexistente.includes(
      'cartão Carrefour'
    ),
    'mensagem vazia usa PT-BR revisado'
  );

  const aprovados =
    testes.filter(
      item =>
        item.ok
    ).length;

  const falhas =
    testes.filter(
      item =>
        !item.ok
    );

  const detalhes =
    falhas.length
      ? '\n\nFalhas:\n' +
        falhas
          .map(item =>
            item.id +
            ' - ' +
            item.detalhe
          )
          .join(
            '\n'
          )
      : '';

  if (!silencioso) SpreadsheetApp
    .getUi()
    .alert(
      'v1.2.5 — Acabamento de faturas',
      aprovados +
        '/' +
        testes.length +
        ' testes aprovados.' +
        detalhes,
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return {
    ok:
      aprovados ===
      testes.length,
    aprovados:
      aprovados,
    total:
      testes.length,
    falhas:
      falhas,
    testes:
      testes
  };
}

function testarRoteamentoConsultaFaturasRC3F1(silencioso) {
  const casos = [
    {
      id: 'FAT-R01',
      texto:
        'qual minha fatura deste mes?',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R02',
      texto:
        'qual a fatura do Carrefour?',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R03',
      texto:
        'fatura do Carrefour de outubro',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R04',
      texto:
        'quais faturas estao abertas?',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R05',
      texto:
        'quanto tenho de fatura em aberto?',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R06',
      texto:
        'qual minha proxima fatura?',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R07',
      texto:
        'mostre os itens da fatura do Carrefour deste mes',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R08',
      texto:
        'essa fatura do Carrefour ja foi paga?',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R09',
      texto:
        'faturas futuras',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R10',
      texto:
        'paguei a fatura do Carrefour hoje',
      esperado:
        'PagamentoFatura'
    },
    {
      id: 'FAT-R11',
      texto:
        'quitei a fatura do Carrefour',
      esperado:
        'PagamentoFatura'
    },
    {
      id: 'FAT-R12',
      texto:
        'quais foram meus 5 maiores gastos deste mes?',
      esperado:
        'ConsultaAvancada'
    },
    {
      id: 'FAT-R13',
      texto:
        'quanto falta pagar da fatura do Carrefour?',
      esperado:
        'ConsultaFaturas'
    },
    {
      id: 'FAT-R14',
      texto:
        'quero pagar a fatura do Carrefour hoje',
      esperado:
        'PagamentoFatura'
    }
  ];

  const resultados =
    casos.map(
      caso => {
        const obtido =
          rotearOperacaoDeterministicaV122_(
            caso.texto
          );

        return {
          id:
            caso.id,
          ok:
            obtido ===
            caso.esperado,
          esperado:
            caso.esperado,
          obtido:
            obtido,
          texto:
            caso.texto
        };
      }
    );

  const aprovados =
    resultados.filter(
      item =>
        item.ok
    ).length;

  const falhas =
    resultados.filter(
      item =>
        !item.ok
    );

  const detalheFalhas =
    falhas.length
      ? '\n\nFalhas:\n' +
        falhas
          .map(
            item =>
              item.id +
              ': esperado=' +
              item.esperado +
              ' | obtido=' +
              (
                item.obtido ||
                '(vazio)'
              )
          )
          .join('\n')
      : '';

  if (!silencioso) SpreadsheetApp
    .getUi()
    .alert(
      'v1.2.5 — Roteamento de faturas',
      aprovados +
        '/' +
        casos.length +
        ' testes aprovados.' +
        detalheFalhas,
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return {
    ok:
      aprovados ===
      casos.length,
    aprovados:
      aprovados,
    total:
      casos.length,
    falhas:
      falhas,
    testes:
      resultados
  };
}


function validarTransacao_(tx) {
  const allowedOperations = [
    'Movimentacao',
    'PagamentoFatura',
    'ConsultaFaturas',
    'TransferenciaConta',
    'Recorrencia',
    'EditarTransacao',
    'ExcluirTransacao',
    'DesfazerOperacao',
    'CriarAssinatura',
    'ConsultaAssinaturas',
    'AlterarAssinatura',
    'StatusAssinatura',
    'CriarMeta',
    'AportarMeta',
    'ConsultaMetas',
    'StatusMeta',
    'ConsultaFinanceira',
    'ConsultaInsights',
    'ConsultaAvancada',
    'ConsultaLivre',
    'GerarRelatorio'
  ];

  if (
    !allowedOperations.includes(
      tx.operacao
    )
  ) {
    return {
      ok: false,
      mensagem: 'Operacao financeira invalida.'
    };
  }

  if (
    tx.operacao ===
    'EditarTransacao'
  ) {
    const textFilterValues = [
      tx.filtroId,
      tx.filtroDescricao,
      tx.filtroCategoria,
      tx.filtroConta,
      tx.filtroCartao,
      tx.filtroData,
      tx.filtroDataInicio,
      tx.filtroDataFim
    ];

    const hasTextFilter =
      textFilterValues.some(
        value =>
          String(
            value || ''
          ).trim()
      );

    const hasEnumFilter =
      [
        tx.filtroTipo,
        tx.filtroMeioPagamento
      ].some(value => {
        const normalized =
          normalizarTexto_(
            value
          );

        return (
          normalized &&
          normalized !==
            'nao informado'
        );
      });

    const filterValue =
      Number(
        tx.filtroValor || 0
      );

    const hasFilterValue =
      Number.isFinite(
        filterValue
      ) &&
      filterValue > 0;

    if (
      !hasTextFilter &&
      !hasEnumFilter &&
      !hasFilterValue
    ) {
      return {
        ok: false,
        mensagem:
          'Informe qual lancamento deve ser alterado.'
      };
    }

    const hasTextUpdate =
      [
        tx.novoDescricao,
        tx.novoFavorecido,
        tx.novaCategoria,
        tx.novaConta,
        tx.novaObservacao
      ].some(
        value =>
          String(
            value || ''
          ).trim()
      );

    const novoMeio =
      normalizarTexto_(
        tx.novoMeioPagamento
      );

    const hasPaymentUpdate =
      novoMeio &&
      novoMeio !==
        'nao informado';

    const newValue =
      Number(
        tx.novoValor || 0
      );

    const hasValueUpdate =
      Number.isFinite(
        newValue
      ) &&
      newValue > 0;

    if (
      !hasTextUpdate &&
      !hasPaymentUpdate &&
      !hasValueUpdate
    ) {
      return {
        ok: false,
        mensagem:
          'Informe o que deve ser alterado no lancamento.'
      };
    }

    if (
      tx.novoValor !== undefined &&
      tx.novoValor !== null &&
      Number(tx.novoValor) < 0
    ) {
      return {
        ok: false,
        mensagem:
          'O novo valor da transacao deve ser positivo.'
      };
    }

    const dateFields = [
      tx.filtroData,
      tx.filtroDataInicio,
      tx.filtroDataFim
    ]
      .filter(
        value =>
          String(
            value || ''
          ).trim()
      );

    if (
      dateFields.some(
        value =>
          !/^\d{4}-\d{2}-\d{2}$/.test(
            String(value)
          )
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Data de busca invalida para edicao de transacao.'
      };
    }

    return {
      ok: true
    };
  }


  if (
    tx.operacao ===
    'ExcluirTransacao'
  ) {
    const textFilterValues = [
      tx.filtroId,
      tx.filtroDescricao,
      tx.filtroCategoria,
      tx.filtroConta,
      tx.filtroCartao,
      tx.filtroData,
      tx.filtroDataInicio,
      tx.filtroDataFim
    ];

    const hasTextFilter =
      textFilterValues.some(
        value =>
          String(
            value || ''
          ).trim()
      );

    const hasEnumFilter =
      [
        tx.filtroTipo,
        tx.filtroMeioPagamento
      ].some(value => {
        const normalized =
          normalizarTexto_(
            value
          );

        return (
          normalized &&
          normalized !==
            'nao informado'
        );
      });

    const filterValue =
      Number(
        tx.filtroValor || 0
      );

    const hasFilterValue =
      Number.isFinite(
        filterValue
      ) &&
      filterValue > 0;

    if (
      !hasTextFilter &&
      !hasEnumFilter &&
      !hasFilterValue
    ) {
      return {
        ok: false,
        mensagem:
          'Informe qual lancamento deve ser excluido.'
      };
    }

    const dateFields = [
      tx.filtroData,
      tx.filtroDataInicio,
      tx.filtroDataFim
    ]
      .filter(
        value =>
          String(
            value || ''
          ).trim()
      );

    if (
      dateFields.some(
        value =>
          !/^\d{4}-\d{2}-\d{2}$/.test(
            String(value)
          )
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Data de busca invalida para exclusao de transacao.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'DesfazerOperacao'
  ) {
    return {
      ok: true
    };
  }



  if (
    tx.operacao ===
    'ConsultaFaturas'
  ) {
    const consultas = [
      'ResumoCompetencia',
      'Itens',
      'Abertas',
      'TotalEmAberto',
      'Proxima',
      'Status'
    ];

    if (
      !consultas.includes(
        tx.consultaFatura
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Tipo de consulta de fatura invalido.'
      };
    }

    const competencia =
      String(
        tx.competenciaConsultaFatura ||
        ''
      ).trim();

    if (
      competencia &&
      !/^\d{4}-\d{2}$/.test(
        competencia
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Competencia de fatura invalida. Use YYYY-MM.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'ConsultaAvancada'
  ) {
    const tipos = [
      'Busca',
      'RankingAgrupado',
      'MaioresLancamentos',
      'CompararPeriodos',
      'CrescimentoCategorias'
    ];

    if (
      !tipos.includes(
        tx.consultaAvancada
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Tipo de consulta avancada invalido.'
      };
    }

    const validacao =
      validarConsultaAvancadaV53_(
        tx,
        new Date()
      );

    if (!validacao.ok) {
      return {
        ok: false,
        mensagem:
          validacao.erro
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'ConsultaInsights'
  ) {
    const consultas = [
      'Resumo',
      'MaiorAlerta',
      'GastosAcimaNormal',
      'MudancasMes',
      'Economia',
      'Positivos'
    ];

    if (
      !consultas.includes(
        tx.consultaInsight
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Consulta de insights invalida.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'ConsultaLivre'
  ) {
    if (
      !String(
        tx.perguntaLivre || ''
      ).trim()
    ) {
      return {
        ok: false,
        mensagem:
          'Pergunta analitica vazia.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'GerarRelatorio'
  ) {
    const tipos = [
      'ResumoMensal',
      'DiagnosticoCompleto',
      'Forecast',
      'OrcamentosMetas',
      'Assinaturas',
      'Executivo'
    ];

    if (
      !tipos.includes(
        tx.tipoRelatorio
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Tipo de relatorio invalido.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'ConsultaFinanceira'
  ) {
    const consultas = [
      'ResumoMes',
      'GastosPorCategoria',
      'CompromissosFuturos',
      'ProjecaoMes',
      'Diagnostico',
      'SaudeFinanceira',
      'ComparacaoMensal',
      'Anomalias',
      'Tendencias',
      'RitmoOrcamentos',
      'Forecast3Meses',
      'SaldoProjetado',
      'FaturasFuturas'
    ];

    if (
      !consultas.includes(
        tx.consultaFinanceira
      )
    ) {
      return {
        ok: false,
        mensagem: 'Consulta financeira invalida.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'ConsultaMetas'
  ) {
    const consultas = [
      'Resumo',
      'ListarAtivas',
      'Detalhe',
      'AporteNecessario'
    ];

    if (
      !consultas.includes(
        tx.consultaMeta
      )
    ) {
      return {
        ok: false,
        mensagem: 'Consulta de metas invalida.'
      };
    }

    if (
      [
        'Detalhe',
        'AporteNecessario'
      ].includes(
        tx.consultaMeta
      ) &&
      !String(
        tx.nomeMeta || ''
      ).trim()
    ) {
      return {
        ok: false,
        mensagem: 'Informe qual meta deve ser consultada.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'CriarMeta'
  ) {
    const valorAlvo =
      Number(
        tx.valorAlvoMeta || 0
      );

    if (
      !String(
        tx.nomeMeta || ''
      ).trim()
    ) {
      return {
        ok: false,
        mensagem: 'Informe o nome da meta.'
      };
    }

    if (
      !Number.isFinite(valorAlvo) ||
      valorAlvo <= 0
    ) {
      return {
        ok: false,
        mensagem: 'Informe um valor alvo valido para a meta.'
      };
    }

    if (
      String(
        tx.dataAlvoMeta || ''
      ).trim() &&
      !/^\d{4}-\d{2}-\d{2}$/.test(
        String(
          tx.dataAlvoMeta
        )
      )
    ) {
      return {
        ok: false,
        mensagem: 'Data alvo da meta invalida.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'AportarMeta'
  ) {
    const valorAporte =
      Number(
        tx.valorAporteMeta ||
        tx.valor ||
        0
      );

    if (
      !String(
        tx.nomeMeta || ''
      ).trim()
    ) {
      return {
        ok: false,
        mensagem: 'Informe qual meta recebera o aporte.'
      };
    }

    if (
      !Number.isFinite(valorAporte) ||
      valorAporte <= 0
    ) {
      return {
        ok: false,
        mensagem: 'Informe um valor valido para o aporte.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'StatusMeta'
  ) {
    if (
      !String(
        tx.nomeMeta || ''
      ).trim()
    ) {
      return {
        ok: false,
        mensagem: 'Informe qual meta deve ter o status alterado.'
      };
    }

    if (
      ![
        'Ativa',
        'Pausada',
        'Cancelada'
      ].includes(
        tx.statusMeta
      )
    ) {
      return {
        ok: false,
        mensagem: 'Status de meta invalido.'
      };
    }

    return {
      ok: true
    };
  }

  // Criacao de assinatura tem contrato proprio e nao exige
  // os campos transacionais genericos (tipo/data/valor).
  if (
    tx.operacao ===
    'CriarAssinatura'
  ) {
    // Se o Gemini marcou revisao, deixa o fluxo principal exibir
    // motivoRevisao em vez de substituir por erro generico.
    if (
      tx.precisaRevisao ===
      true
    ) {
      return {
        ok: true
      };
    }

    const servico =
      String(
        tx.servicoAssinatura ||
        tx.descricao ||
        ''
      ).trim();

    const valor =
      Number(
        tx.valorAssinatura ||
        tx.valor ||
        0
      );

    const dia =
      Number(
        tx.diaAssinatura ||
        tx.diaRecorrencia ||
        0
      );

    if (!servico) {
      return {
        ok: false,
        mensagem:
          'Informe qual servico deve ser cadastrado como assinatura.'
      };
    }

    if (
      !Number.isFinite(valor) ||
      valor <= 0
    ) {
      return {
        ok: false,
        mensagem:
          'Informe um valor mensal valido para a assinatura.'
      };
    }

    if (
      !Number.isInteger(dia) ||
      dia < 1 ||
      dia > 31
    ) {
      return {
        ok: false,
        mensagem:
          'Informe um dia de cobranca valido para a assinatura.'
      };
    }

    return {
      ok: true
    };
  }

  // Consultas de assinatura nao exigem valor/data transacional.
  if (
    tx.operacao ===
    'ConsultaAssinaturas'
  ) {
    const consultas = [
      'Resumo',
      'Proximos7Dias',
      'MaisCara',
      'EconomiaCancelamento',
      'ListarAtivas',
      'ProximaCobranca'
    ];

    if (
      !consultas.includes(
        tx.consultaAssinatura
      )
    ) {
      return {
        ok: false,
        mensagem: 'Consulta de assinaturas invalida.'
      };
    }

    return {
      ok: true
    };
  }

  // Alteracoes de assinatura sao validadas sem exigir tx.valor.
  if (
    tx.operacao ===
    'AlterarAssinatura'
  ) {
    if (
      !String(
        tx.servicoAssinatura || ''
      ).trim()
    ) {
      return {
        ok: false,
        mensagem: 'Informe qual assinatura deve ser alterada.'
      };
    }

    const novoValor =
      Number(
        tx.novoValorAssinatura || 0
      );

    const novoDia =
      Number(
        tx.novoDiaAssinatura || 0
      );

    const novoPlano =
      String(
        tx.novoPlanoAssinatura || ''
      ).trim();

    const valorValido =
      Number.isFinite(novoValor) &&
      novoValor > 0;

    const diaValido =
      Number.isInteger(novoDia) &&
      novoDia >= 1 &&
      novoDia <= 31;

    if (
      !valorValido &&
      !diaValido &&
      !novoPlano
    ) {
      return {
        ok: false,
        mensagem:
          'Informe o novo valor, novo dia de cobranca ou novo plano da assinatura.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'StatusAssinatura'
  ) {
    if (
      !String(
        tx.servicoAssinatura || ''
      ).trim()
    ) {
      return {
        ok: false,
        mensagem: 'Informe qual assinatura deve ter o status alterado.'
      };
    }

    if (
      ![
        'Ativa',
        'Pausada',
        'Cancelada'
      ].includes(
        tx.statusAssinatura
      )
    ) {
      return {
        ok: false,
        mensagem: 'Status de assinatura invalido.'
      };
    }

    return {
      ok: true
    };
  }

  // --------------------------------------------------------
  // CONTRATOS ESPECIFICOS: TRANSFERENCIA / PAGAMENTO DE FATURA
  // --------------------------------------------------------
  // Essas operacoes possuem armazenamento e processamento proprios.
  // O schema focado nao inclui `tipo`, portanto nao devem cair na
  // validacao transacional generica de Receita/Despesa/Transferencia.
  if (
    tx.operacao ===
    'TransferenciaConta'
  ) {
    const transferValue =
      Number(
        tx.valor
      );

    if (
      !Number.isFinite(
        transferValue
      ) ||
      transferValue <= 0
    ) {
      return {
        ok: false,
        mensagem:
          'Valor da transferencia ausente ou invalido.'
      };
    }

    if (
      !/^\d{4}-\d{2}-\d{2}$/.test(
        String(
          tx.data || ''
        )
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Data da transferencia ausente ou invalida.'
      };
    }

    const transferDate =
      parseIsoDate_(
        tx.data
      );

    if (
      isNaN(
        transferDate.getTime()
      )
    ) {
      return {
        ok: false,
        mensagem:
          'A data da transferencia nao existe.'
      };
    }

    return {
      ok: true
    };
  }

  if (
    tx.operacao ===
    'PagamentoFatura'
  ) {
    const paymentValue =
      Number(
        tx.valor
      );

    if (
      !Number.isFinite(
        paymentValue
      ) ||
      paymentValue <= 0
    ) {
      return {
        ok: false,
        mensagem:
          'Valor do pagamento da fatura ausente ou invalido.'
      };
    }

    if (
      !/^\d{4}-\d{2}-\d{2}$/.test(
        String(
          tx.data || ''
        )
      )
    ) {
      return {
        ok: false,
        mensagem:
          'Data do pagamento da fatura ausente ou invalida.'
      };
    }

    const paymentDate =
      parseIsoDate_(
        tx.data
      );

    if (
      isNaN(
        paymentDate.getTime()
      )
    ) {
      return {
        ok: false,
        mensagem:
          'A data do pagamento da fatura nao existe.'
      };
    }

    return {
      ok: true
    };
  }

  const allowedTypes = [
    'Receita',
    'Despesa',
    'Transferencia'
  ];

  if (!allowedTypes.includes(tx.tipo)) {
    return {
      ok: false,
      mensagem: 'Tipo de movimentacao invalido.'
    };
  }

  const value = Number(tx.valor);

  if (
    !Number.isFinite(value) ||
    value <= 0
  ) {
    return {
      ok: false,
      mensagem: 'Valor ausente ou invalido.'
    };
  }

  if (
    !/^\d{4}-\d{2}-\d{2}$/.test(
      String(tx.data || '')
    )
  ) {
    return {
      ok: false,
      mensagem: 'Data ausente ou invalida.'
    };
  }

  const date = parseIsoDate_(tx.data);

  if (isNaN(date.getTime())) {
    return {
      ok: false,
      mensagem: 'A data retornada nao existe.'
    };
  }

  if (tx.operacao === 'Movimentacao') {
    const parcelas =
      Math.max(
        1,
        Number(tx.parcelas || 1)
      );

    if (
      !Number.isInteger(parcelas) ||
      parcelas < 1 ||
      parcelas > 60
    ) {
      return {
        ok: false,
        mensagem: 'Quantidade de parcelas invalida. Use entre 1 e 60.'
      };
    }
  }

  if (tx.operacao === 'Recorrencia') {
    const dia =
      Number(tx.diaRecorrencia);

    if (
      tx.frequenciaRecorrencia !== 'Mensal'
    ) {
      return {
        ok: false,
        mensagem: 'Apenas recorrencia mensal esta habilitada nesta versao.'
      };
    }

    if (
      !Number.isInteger(dia) ||
      dia < 1 ||
      dia > 31
    ) {
      return {
        ok: false,
        mensagem: 'Dia da recorrencia invalido.'
      };
    }
  }

  return {
    ok: true
  };
}

function parseIsoDate_(iso) {
  const parts =
    String(iso)
      .split('-')
      .map(Number);

  return new Date(
    parts[0],
    parts[1] - 1,
    parts[2],
    12,
    0,
    0
  );
}

function safeText_(value) {
  let text =
    String(
      value == null
        ? ''
        : value
    );

  if (/^[=+\-@]/.test(text)) {
    text = "'" + text;
  }

  return text;
}

function montarConfirmacao_(tx) {
  const detalhes = [
    tx.tipo + ' registrada',
    'R$ ' +
      Number(tx.valor)
        .toFixed(2)
        .replace('.', ','),
    tx.descricao || '',
    tx.categoria || '',
    tx.conta || 'Nao informado'
  ];

  if (tx.favorecido) detalhes.push('Favorecido: ' + tx.favorecido);
  if (tx.meioPagamento && tx.meioPagamento !== 'Nao informado') detalhes.push('Meio: ' + tx.meioPagamento);

  if (tx.meioPagamento === 'Credito') {
    detalhes.push(
      'Cartao: ' +
      (tx.cartao || 'Nao informado')
    );

    detalhes.push(
      'Parcelas: ' +
      Math.max(
        1,
        Number(tx.parcelas || 1)
      )
    );
  }

  return detalhes
    .filter(Boolean)
    .join(' · ');
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 1.1
// Auditoria + localizacao segura de transacoes
// ===================================================================

function configurarAuditoria_(sheet) {
  const headers = [
    'ID',
    'Data',
    'Operacao',
    'Entidade',
    'Registro ID',
    'Antes',
    'Depois',
    'Texto original',
    'Origem',
    'Request ID',
    'Sessao',
    'Registrado em',
    'Desfeito',
    'Desfeito em'
  ];

  if (sheet.getLastRow() === 0) {
    sheet
      .getRange(
        1,
        1,
        1,
        headers.length
      )
      .setValues([headers]);
  } else {
    const atuais =
      sheet
        .getRange(
          1,
          1,
          1,
          headers.length
        )
        .getValues()[0]
        .map(value =>
          String(value || '').trim()
        );

    const precisaAtualizar =
      headers.some(
        (header, index) =>
          atuais[index] !== header
      );

    if (precisaAtualizar) {
      // Atualiza apenas a linha de cabecalho.
      // Registros existentes nunca sao apagados.
      sheet
        .getRange(
          1,
          1,
          1,
          headers.length
        )
        .setValues([headers]);
    }
  }

  formatHeader_(
    sheet.getRange(
      1,
      1,
      1,
      headers.length
    )
  );

  sheet.setFrozenRows(1);
  sheet.getRange('B:B')
    .setNumberFormat(
      'dd/MM/yyyy HH:mm:ss'
    );
  sheet.getRange('L:L')
    .setNumberFormat(
      'dd/MM/yyyy HH:mm:ss'
    );
  sheet.getRange('N:N')
    .setNumberFormat(
      'dd/MM/yyyy HH:mm:ss'
    );

  const widths = [
    190, 145, 170, 130, 180, 320, 320,
    320, 120, 190, 190, 145, 90, 145
  ];

  widths.forEach(
    (width, index) => {
      sheet.setColumnWidth(
        index + 1,
        width
      );
    }
  );
}

function chaveAuditoriaSensivel_(key) {
  const normalized =
    normalizarTexto_(
      key
    )
      .replace(
        /[^a-z0-9]/g,
        ''
      );

  return (
    normalized.includes('apikey') ||
    normalized.includes('geminikey') ||
    normalized.includes('token') ||
    normalized.includes('secret') ||
    normalized.includes('password') ||
    normalized.includes('credential') ||
    normalized.includes('spreadsheetid') ||
    normalized === 'properties' ||
    normalized === 'scriptproperties' ||
    normalized === 'config' ||
    normalized === 'configuration'
  );
}

function prepararSnapshotAuditoria_(
  value,
  seen
) {
  if (
    value === undefined ||
    typeof value === 'function'
  ) {
    return undefined;
  }

  if (value === null) {
    return null;
  }

  if (value instanceof Date) {
    return value.toISOString();
  }

  if (
    typeof value !== 'object'
  ) {
    return value;
  }

  const refs =
    seen || [];

  if (
    refs.indexOf(value) !== -1
  ) {
    return '[Circular]';
  }

  const nextSeen =
    refs.concat([value]);

  if (Array.isArray(value)) {
    return value
      .map(item =>
        prepararSnapshotAuditoria_(
          item,
          nextSeen
        )
      )
      .filter(
        item =>
          item !== undefined
      );
  }

  const result = {};

  Object.keys(value)
    .forEach(key => {
      if (
        chaveAuditoriaSensivel_(
          key
        )
      ) {
        return;
      }

      const clean =
        prepararSnapshotAuditoria_(
          value[key],
          nextSeen
        );

      if (
        clean !== undefined
      ) {
        result[key] = clean;
      }
    });

  return result;
}

function serializarSnapshotAuditoria_(
  value
) {
  const preparado =
    prepararSnapshotAuditoria_(
      value,
      []
    );

  if (preparado === undefined) {
    return '';
  }

  return JSON.stringify(
    preparado
  );
}

function gerarIdAuditoria_() {
  const timestamp =
    Utilities.formatDate(
      new Date(),
      FINANCE_AI.TIMEZONE,
      'yyyyMMdd-HHmmss'
    );

  const suffix =
    Utilities
      .getUuid()
      .replace(
        /-/g,
        ''
      )
      .slice(
        0,
        8
      )
      .toUpperCase();

  return (
    'AUD-' +
    timestamp +
    '-' +
    suffix
  );
}

function registrarAuditoria_(evento) {
  const data =
    evento &&
    evento.data instanceof Date
      ? new Date(
          evento.data.getTime()
        )
      : new Date();

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.AUDIT
    );

  configurarAuditoria_(
    sheet
  );

  const id =
    gerarIdAuditoria_();

  const registradoEm =
    new Date();

  const row = [
    id,
    data,
    safeText_(
      evento &&
      evento.operacao
        ? evento.operacao
        : ''
    ),
    safeText_(
      evento &&
      evento.entidade
        ? evento.entidade
        : ''
    ),
    safeText_(
      evento &&
      evento.registroId
        ? evento.registroId
        : ''
    ),
    serializarSnapshotAuditoria_(
      evento
        ? evento.antes
        : null
    ),
    serializarSnapshotAuditoria_(
      evento
        ? evento.depois
        : null
    ),
    safeText_(
      evento &&
      evento.textoOriginal
        ? evento.textoOriginal
        : ''
    ),
    safeText_(
      evento &&
      evento.origem
        ? evento.origem
        : ''
    ),
    safeText_(
      evento &&
      evento.requestId
        ? evento.requestId
        : ''
    ),
    safeText_(
      evento &&
      evento.sessionId
        ? evento.sessionId
        : ''
    ),
    registradoEm,
    false,
    ''
  ];

  sheet.appendRow(
    row
  );

  return {
    id: id,
    linha:
      sheet.getLastRow(),
    registradoEm:
      registradoEm
  };
}

function dinheiroParaCentavosV12_(
  value
) {
  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return null;
  }

  let numberValue = null;

  if (
    typeof value === 'number'
  ) {
    numberValue = value;
  } else {
    let text =
      String(value)
        .trim()
        .replace(
          /R\$/gi,
          ''
        )
        .replace(
          /\s/g,
          ''
        );

    if (
      text.includes(',') &&
      text.includes('.')
    ) {
      text =
        text
          .replace(
            /\./g,
            ''
          )
          .replace(
            ',',
            '.'
          );
    } else if (
      text.includes(',')
    ) {
      text =
        text.replace(
          ',',
          '.'
        );
    }

    numberValue =
      Number(text);
  }

  if (
    !Number.isFinite(
      numberValue
    )
  ) {
    return null;
  }

  return Math.round(
    numberValue * 100
  );
}

function chaveDataCivilV12_(
  value
) {
  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  if (
    value instanceof Date
  ) {
    if (
      isNaN(
        value.getTime()
      )
    ) {
      return '';
    }

    return Utilities.formatDate(
      value,
      FINANCE_AI.TIMEZONE,
      'yyyy-MM-dd'
    );
  }

  const text =
    String(value)
      .trim();

  const isoMatch =
    text.match(
      /^(\d{4})-(\d{2})-(\d{2})$/
    );

  if (isoMatch) {
    const parsed =
      parseIsoDate_(
        text
      );

    if (
      !isNaN(
        parsed.getTime()
      ) &&
      Utilities.formatDate(
        parsed,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM-dd'
      ) === text
    ) {
      return text;
    }

    return '';
  }

  const brMatch =
    text.match(
      /^(\d{2})\/(\d{2})\/(\d{4})$/
    );

  if (brMatch) {
    const day =
      Number(brMatch[1]);
    const month =
      Number(brMatch[2]);
    const year =
      Number(brMatch[3]);

    const parsed =
      new Date(
        year,
        month - 1,
        day,
        12,
        0,
        0
      );

    const key =
      Utilities.formatDate(
        parsed,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM-dd'
      );

    const expected =
      [
        year,
        String(month)
          .padStart(2, '0'),
        String(day)
          .padStart(2, '0')
      ].join('-');

    return (
      key === expected
        ? key
        : ''
    );
  }

  return '';
}

function limparEspacosTextoV12_(
  value
) {
  return normalizarTexto_(
    value
  )
    .replace(
      /\s+/g,
      ' '
    )
    .trim();
}

function cabecalhoTransacoesV12_(
  sheet
) {
  const lastColumn =
    Math.max(
      16,
      sheet.getLastColumn()
    );

  const headers =
    sheet
      .getRange(
        1,
        1,
        1,
        lastColumn
      )
      .getValues()[0];

  const map = {};

  headers.forEach(
    (header, index) => {
      const key =
        limparEspacosTextoV12_(
          header
        );

      if (key) {
        map[key] = index;
      }
    }
  );

  return {
    headers: headers,
    map: map,
    lastColumn: lastColumn
  };
}

function valorColunaTransacaoV12_(
  row,
  map,
  header
) {
  const key =
    limparEspacosTextoV12_(
      header
    );

  const index =
    map[key];

  return (
    index === undefined
      ? ''
      : row[index]
  );
}

function mapearLinhaTransacaoV12_(
  row,
  rowNumber,
  map
) {
  return {
    id:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'ID'
        ) || ''
      ),
    data:
      valorColunaTransacaoV12_(
        row,
        map,
        'Data'
      ),
    tipo:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Tipo'
        ) || ''
      ),
    descricao:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Descricao'
        ) || ''
      ),
    categoria:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Categoria'
        ) || ''
      ),
    valor:
      Number(
        valorColunaTransacaoV12_(
          row,
          map,
          'Valor'
        ) || 0
      ),
    conta:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Conta'
        ) || ''
      ),
    meioPagamento:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Meio de pagamento'
        ) || ''
      ),
    cartao:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Cartao'
        ) || ''
      ),
    parcelas:
      valorColunaTransacaoV12_(
        row,
        map,
        'Parcelas'
      ),
    observacao:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Observacao'
        ) || ''
      ),
    textoOriginal:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Texto original'
        ) || ''
      ),
    registradoEm:
      valorColunaTransacaoV12_(
        row,
        map,
        'Registrado em'
      ),
    parcelaAtual:
      valorColunaTransacaoV12_(
        row,
        map,
        'Parcela atual'
      ),
    grupoParcelamento:
      String(
        valorColunaTransacaoV12_(
          row,
          map,
          'Grupo parcelamento'
        ) || ''
      ),
    dataCompra:
      valorColunaTransacaoV12_(
        row,
        map,
        'Data da compra'
      ),
    favorecido: String(valorColunaTransacaoV12_(row, map, 'Favorecido') || ''),
    _linha:
      rowNumber
  };
}

function correspondeTextoExatoV12_(
  atual,
  filtro
) {
  return (
    limparEspacosTextoV12_(
      atual
    ) ===
    limparEspacosTextoV12_(
      filtro
    )
  );
}

function correspondeDescricaoV12_(
  atual,
  filtro
) {
  const busca =
    limparEspacosTextoV12_(
      filtro
    );

  if (!busca) {
    return true;
  }

  return limparEspacosTextoV12_(
    atual
  ).includes(
    busca
  );
}

function localizarTransacoes_(
  filtros
) {
  const criterios =
    filtros || {};

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return [];
  }

  const schema =
    cabecalhoTransacoesV12_(
      sheet
    );

  const rows =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        schema.lastColumn
      )
      .getValues();

  const filtroValor =
    criterios.valor === undefined ||
    criterios.valor === null ||
    criterios.valor === ''
      ? null
      : dinheiroParaCentavosV12_(
          criterios.valor
        );

  const filtroData =
    chaveDataCivilV12_(
      criterios.data
    );

  const filtroInicio =
    chaveDataCivilV12_(
      criterios.dataInicio
    );

  const filtroFim =
    chaveDataCivilV12_(
      criterios.dataFim
    );

  if (
    criterios.valor !== undefined &&
    criterios.valor !== null &&
    criterios.valor !== '' &&
    filtroValor === null
  ) {
    return [];
  }

  if (
    criterios.data &&
    !filtroData
  ) {
    return [];
  }

  if (
    criterios.dataInicio &&
    !filtroInicio
  ) {
    return [];
  }

  if (
    criterios.dataFim &&
    !filtroFim
  ) {
    return [];
  }

  const resultados =
    rows
      .map(
        (row, index) =>
          mapearLinhaTransacaoV12_(
            row,
            index + 2,
            schema.map
          )
      )
      .filter(tx => {
        if (
          criterios.id &&
          String(tx.id) !==
            String(
              criterios.id
            )
        ) {
          return false;
        }

        if (
          criterios.descricao &&
          !correspondeDescricaoV12_(
            tx.descricao,
            criterios.descricao
          )
        ) {
          return false;
        }

        const textFilters = [
          [
            'categoria',
            tx.categoria
          ],
          [
            'conta',
            tx.conta
          ],
          [
            'cartao',
            tx.cartao
          ],
          [
            'tipo',
            tx.tipo
          ],
          [
            'meioPagamento',
            tx.meioPagamento
          ]
        ];

        for (
          let i = 0;
          i <
          textFilters.length;
          i++
        ) {
          const field =
            textFilters[i][0];

          const atual =
            textFilters[i][1];

          if (
            criterios[field] &&
            !correspondeTextoExatoV12_(
              atual,
              criterios[field]
            )
          ) {
            return false;
          }
        }

        if (
          filtroValor !== null &&
          dinheiroParaCentavosV12_(
            tx.valor
          ) !== filtroValor
        ) {
          return false;
        }

        const dataTx =
          chaveDataCivilV12_(
            tx.data
          );

        if (
          filtroData &&
          dataTx !== filtroData
        ) {
          return false;
        }

        if (
          filtroInicio &&
          (
            !dataTx ||
            dataTx < filtroInicio
          )
        ) {
          return false;
        }

        if (
          filtroFim &&
          (
            !dataTx ||
            dataTx > filtroFim
          )
        ) {
          return false;
        }

        return true;
      });

  resultados.sort(
    (a, b) => {
      const dateA =
        a.data instanceof Date
          ? a.data.getTime()
          : 0;

      const dateB =
        b.data instanceof Date
          ? b.data.getTime()
          : 0;

      if (
        dateA !== dateB
      ) {
        return (
          dateB - dateA
        );
      }

      const regA =
        a.registradoEm instanceof Date
          ? a.registradoEm.getTime()
          : 0;

      const regB =
        b.registradoEm instanceof Date
          ? b.registradoEm.getTime()
          : 0;

      if (
        regA !== regB
      ) {
        return (
          regB - regA
        );
      }

      return (
        b._linha -
        a._linha
      );
    }
  );

  return resultados;
}

function resolverTransacaoUnica_(
  filtros
) {
  const candidatos =
    localizarTransacoes_(
      filtros
    );

  if (
    candidatos.length === 0
  ) {
    return {
      status:
        'nao_encontrada',
      quantidade: 0
    };
  }

  if (
    candidatos.length === 1
  ) {
    return {
      status:
        'encontrada',
      quantidade: 1,
      transacao:
        candidatos[0]
    };
  }

  return {
    status:
      'ambiguo',
    quantidade:
      candidatos.length,
    candidatos:
      candidatos
  };
}

function criarTransacaoQaV12_(
  overrides
) {
  const base = {
    id:
      'QA-V12-' +
      Utilities
        .getUuid()
        .slice(
          0,
          8
        ),
    data:
      new Date(
        2026,
        8,
        10,
        12,
        0,
        0
      ),
    tipo:
      'Despesa',
    descricao:
      'Mercado QA V12',
    categoria:
      'Alimentação',
    valor:
      19.9,
    conta:
      'Conta QA',
    meioPagamento:
      'Pix',
    cartao:
      '',
    parcelas: 1,
    observacao:
      'Fixture Fase 1.1',
    textoOriginal:
      'QA Finance AI Lite v1.2',
    registradoEm:
      new Date(),
    parcelaAtual: '',
    grupoParcelamento: '',
    dataCompra: ''
  };

  return Object.assign(
    base,
    overrides || {}
  );
}

function appendTransacaoQaV12_(
  sheet,
  tx
) {
  sheet.appendRow([
    tx.id,
    tx.data,
    tx.tipo,
    tx.descricao,
    tx.categoria,
    tx.valor,
    tx.conta,
    tx.meioPagamento,
    tx.cartao,
    tx.parcelas,
    tx.observacao,
    tx.textoOriginal,
    tx.registradoEm,
    tx.parcelaAtual,
    tx.grupoParcelamento,
    tx.dataCompra
  ]);

  return tx.id;
}

function removerTransacoesQaV12_(
  ids
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return;
  }

  const idSet =
    new Set(
      (ids || [])
        .map(String)
    );

  const values =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        1
      )
      .getValues();

  const rows = [];

  values.forEach(
    (row, index) => {
      if (
        idSet.has(
          String(
            row[0] || ''
          )
        )
      ) {
        rows.push(
          index + 2
        );
      }
    });

  rows
    .sort(
      (a, b) =>
        b - a
    )
    .forEach(
      row =>
        sheet.deleteRow(
          row
        )
    );
}

function removerAuditoriaQaV12_(
  auditIds
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.AUDIT
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return;
  }

  const idSet =
    new Set(
      (auditIds || [])
        .map(String)
    );

  const values =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        1
      )
      .getValues();

  const rows = [];

  values.forEach(
    (row, index) => {
      if (
        idSet.has(
          String(
            row[0] || ''
          )
        )
      ) {
        rows.push(
          index + 2
        );
      }
    });

  rows
    .sort(
      (a, b) =>
        b - a
    )
    .forEach(
      row =>
        sheet.deleteRow(
          row
        )
    );
}

function testarLocalizacaoTransacoesV12() {
  const ss =
    getFinanceSpreadsheet_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!txSheet) {
    throw new Error(
      'Aba Transacoes nao encontrada.'
    );
  }

  const auditSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.AUDIT
    );

  configurarAuditoria_(
    auditSheet
  );

  const fixtureIds = [];
  const auditIds = [];
  const testes = [];

  function assertV12_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id: id,
      ok: ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    const tx1 =
      criarTransacaoQaV12_({
        id:
          'QA-V12-TX-001-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        data:
          new Date(
            2026,
            8,
            8,
            9,
            0,
            0
          ),
        descricao:
          'Supermercado Central QA',
        categoria:
          'Alimentação',
        conta:
          'Conta Principal QA',
        valor:
          19.90,
        registradoEm:
          new Date(
            2026,
            8,
            8,
            9,
            10,
            0
          )
      });

    const tx2 =
      criarTransacaoQaV12_({
        id:
          'QA-V12-TX-002-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        data:
          new Date(
            2026,
            8,
            10,
            11,
            0,
            0
          ),
        descricao:
          'Mercado Bairro QA',
        categoria:
          'Alimentacao',
        conta:
          'Conta Principal QA',
        valor:
          45,
        registradoEm:
          new Date(
            2026,
            8,
            10,
            11,
            5,
            0
          )
      });

    const tx3 =
      criarTransacaoQaV12_({
        id:
          'QA-V12-TX-003-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        data:
          new Date(
            2026,
            8,
            10,
            18,
            0,
            0
          ),
        descricao:
          'Mercado Bairro QA Filial',
        categoria:
          'ALIMENTAÇÃO',
        conta:
          'Conta Principal QA',
        valor:
          45,
        registradoEm:
          new Date(
            2026,
            8,
            10,
            18,
            15,
            0
          )
      });

    const tx4 =
      criarTransacaoQaV12_({
        id:
          'QA-V12-TX-004-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        data:
          new Date(
            2026,
            8,
            11,
            8,
            0,
            0
          ),
        descricao:
          'Transporte QA',
        categoria:
          'Transporte',
        conta:
          'Conta Secundaria QA',
        valor:
          19.91,
        registradoEm:
          new Date(
            2026,
            8,
            11,
            8,
            30,
            0
          )
      });

    [
      tx1,
      tx2,
      tx3,
      tx4
    ].forEach(tx => {
      fixtureIds.push(
        appendTransacaoQaV12_(
          txSheet,
          tx
        )
      );
    });

    SpreadsheetApp.flush();

    const t01 =
      localizarTransacoes_({
        id: tx1.id
      });

    assertV12_(
      'T01',
      t01.length === 1 &&
      t01[0].id === tx1.id,
      'busca por ID'
    );

    const t02 =
      localizarTransacoes_({
        descricao:
          'supermercado'
      });

    assertV12_(
      'T02',
      t02.some(
        item =>
          item.id === tx1.id
      ),
      'descricao parcial'
    );

    const t03 =
      localizarTransacoes_({
        categoria:
          ' alimentacao '
      });

    assertV12_(
      'T03',
      t03.filter(
        item =>
          fixtureIds.includes(
            item.id
          )
      ).length >= 3,
      'categoria sem depender de acento/case'
    );

    const t04 =
      localizarTransacoes_({
        conta:
          'conta secundaria qa'
      });

    assertV12_(
      'T04',
      t04.length === 1 &&
      t04[0].id === tx4.id,
      'busca por conta'
    );

    const t05 =
      localizarTransacoes_({
        valor:
          '19,90'
      });

    assertV12_(
      'T05',
      t05.some(
        item =>
          item.id === tx1.id
      ) &&
      !t05.some(
        item =>
          item.id === tx4.id
      ),
      'busca por valor'
    );

    const t06 =
      localizarTransacoes_({
        data:
          '2026-09-11'
      });

    assertV12_(
      'T06',
      t06.some(
        item =>
          item.id === tx4.id
      ),
      'data civil'
    );

    const t07 =
      localizarTransacoes_({
        dataInicio:
          '2026-09-09',
        dataFim:
          '2026-09-10'
      });

    const t07Fixture =
      t07.filter(
        item =>
          fixtureIds.includes(
            item.id
          )
      );

    assertV12_(
      'T07',
      t07Fixture.length === 2 &&
      t07Fixture.every(
        item =>
          item.id === tx2.id ||
          item.id === tx3.id
      ),
      'intervalo inclusivo'
    );

    const t08 =
      localizarTransacoes_({
        categoria:
          'alimentacao',
        conta:
          'Conta Principal QA',
        valor:
          45
      });

    const t08Fixture =
      t08.filter(
        item =>
          fixtureIds.includes(
            item.id
          )
      );

    assertV12_(
      'T08',
      t08Fixture.length === 2,
      'combinacao AND'
    );

    const t09 =
      localizarTransacoes_({
        id:
          'QA-V12-INEXISTENTE-' +
          Utilities.getUuid()
      });

    assertV12_(
      'T09',
      Array.isArray(t09) &&
      t09.length === 0,
      'resultado inexistente'
    );

    const t10 =
      resolverTransacaoUnica_({
        categoria:
          'alimentacao',
        conta:
          'Conta Principal QA',
        valor:
          45
      });

    assertV12_(
      'T10',
      t10.status ===
        'ambiguo' &&
      t10.quantidade >= 2,
      'ambiguidades nao sao resolvidas automaticamente'
    );

    const t11 =
      localizarTransacoes_({
        categoria:
          'alimentacao',
        conta:
          'Conta Principal QA',
        valor:
          45
      }).filter(
        item =>
          fixtureIds.includes(
            item.id
          )
      );

    assertV12_(
      'T11',
      t11.length === 2 &&
      t11[0].id === tx3.id &&
      t11[1].id === tx2.id,
      'mais recente primeiro'
    );

    assertV12_(
      'T12',
      dinheiroParaCentavosV12_(
        '19,90'
      ) === 1990 &&
      dinheiroParaCentavosV12_(
        19.9
      ) === 1990 &&
      dinheiroParaCentavosV12_(
        '1.234,56'
      ) === 123456,
      'comparacao monetaria em centavos'
    );

    const auditResult =
      registrarAuditoria_({
        operacao:
          'QA_FASE_1_1',
        entidade:
          'Transacao',
        registroId:
          tx1.id,
        antes: {
          valor:
            19.90,
          data:
            tx1.data,
          apiKey:
            'NAO_DEVE_SER_GRAVADA'
        },
        depois: {
          valor:
            20
        },
        textoOriginal:
          'Teste Fase 1.1',
        origem:
          'QA',
        requestId:
          'QA-REQ',
        sessionId:
          'QA-SESSION'
      });

    auditIds.push(
      auditResult.id
    );

    const auditRow =
      auditSheet
        .getRange(
          auditResult.linha,
          1,
          1,
          14
        )
        .getValues()[0];

    assertV12_(
      'T13',
      String(
        auditRow[0] || ''
      ) ===
      auditResult.id &&
      String(
        auditRow[2] || ''
      ) ===
      'QA_FASE_1_1',
      'evento de auditoria gravado'
    );

    const antesText =
      String(
        auditRow[5] || ''
      );

    const depoisText =
      String(
        auditRow[6] || ''
      );

    let antesJson = null;
    let depoisJson = null;

    try {
      antesJson =
        JSON.parse(
          antesText
        );

      depoisJson =
        JSON.parse(
          depoisText
        );
    } catch (e) {
      antesJson = null;
      depoisJson = null;
    }

    assertV12_(
      'T14',
      !!antesJson &&
      !!depoisJson &&
      antesJson.valor === 19.9 &&
      depoisJson.valor === 20 &&
      !Object.prototype
        .hasOwnProperty
        .call(
          antesJson,
          'apiKey'
        ),
      'snapshots JSON validos e sem chave sensivel'
    );

    assertV12_(
      'T15',
      auditRow[12] === false,
      'Desfeito inicia false'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    const resultado = {
      ok:
        aprovados === 15,
      versao:
        FINANCE_AI.VERSION,
      aprovados:
        aprovados,
      total: 15,
      testes:
        testes
    };

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 1.1',
        aprovados +
          '/15 testes aprovados.' +
          (
            aprovados === 15
              ? '\n\nFase 1.1 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return resultado;
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 1.1',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      versao:
        FINANCE_AI.VERSION,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total: 15,
      testes:
        testes
    };
  } finally {
    try {
      removerTransacoesQaV12_(
        fixtureIds
      );
    } catch (cleanupError) {
      console.error(
        'Falha ao limpar fixtures de Transacoes: ' +
        cleanupError
      );
    }

    try {
      removerAuditoriaQaV12_(
        auditIds
      );
    } catch (cleanupError) {
      console.error(
        'Falha ao limpar fixtures de Auditoria: ' +
        cleanupError
      );
    }
  }
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 1.2
// Edicao segura de transacoes com confirmacao + auditoria
// ===================================================================

function normalizarContextoExecucaoV12_(
  contexto
) {
  const input =
    contexto || {};

  return {
    origem:
      safeText_(
        input.origem ||
        'apps-script'
      ),
    requestId:
      safeText_(
        input.requestId ||
        ''
      ),
    sessionId:
      safeText_(
        input.sessionId ||
        ''
      )
  };
}

function snapshotTransacaoV12_(
  tx
) {
  const dataIso =
    value => {
      if (
        value instanceof Date &&
        !isNaN(
          value.getTime()
        )
      ) {
        return value.toISOString();
      }

      return (
        value === null ||
        value === undefined
          ? ''
          : value
      );
    };

  return {
    favorecido: String(tx && tx.favorecido || ''),
    id:
      String(
        tx && tx.id || ''
      ),
    data:
      dataIso(
        tx && tx.data
      ),
    tipo:
      String(
        tx && tx.tipo || ''
      ),
    descricao:
      String(
        tx && tx.descricao || ''
      ),
    categoria:
      String(
        tx && tx.categoria || ''
      ),
    valor:
      Number(
        tx && tx.valor || 0
      ),
    conta:
      String(
        tx && tx.conta || ''
      ),
    meioPagamento:
      String(
        tx &&
        tx.meioPagamento || ''
      ),
    cartao:
      String(
        tx && tx.cartao || ''
      ),
    parcelas:
      Number(
        tx && tx.parcelas || 0
      ),
    observacao:
      String(
        tx && tx.observacao || ''
      ),
    textoOriginal:
      String(
        tx &&
        tx.textoOriginal || ''
      ),
    registradoEm:
      dataIso(
        tx &&
        tx.registradoEm
      ),
    parcelaAtual:
      tx &&
      tx.parcelaAtual !== undefined
        ? tx.parcelaAtual
        : '',
    grupoParcelamento:
      String(
        tx &&
        tx.grupoParcelamento || ''
      ),
    dataCompra:
      dataIso(
        tx &&
        tx.dataCompra
      )
  };
}

function filtrosEdicaoTransacaoV12_(
  tx
) {
  const filtroTipo =
    normalizarTexto_(
      tx.filtroTipo
    ) ===
    'nao informado'
      ? ''
      : String(
          tx.filtroTipo || ''
        ).trim();

  const filtroMeio =
    normalizarTexto_(
      tx.filtroMeioPagamento
    ) ===
    'nao informado'
      ? ''
      : String(
          tx.filtroMeioPagamento || ''
        ).trim();

  const filtroValor =
    Number(
      tx.filtroValor || 0
    );

  return {
    id:
      String(
        tx.filtroId || ''
      ).trim(),
    descricao:
      String(
        tx.filtroDescricao || ''
      ).trim(),
    categoria:
      String(
        tx.filtroCategoria || ''
      ).trim(),
    conta:
      String(
        tx.filtroConta || ''
      ).trim(),
    cartao:
      String(
        tx.filtroCartao || ''
      ).trim(),
    tipo:
      filtroTipo,
    meioPagamento:
      filtroMeio,
    valor:
      Number.isFinite(
        filtroValor
      ) &&
      filtroValor > 0
        ? filtroValor
        : '',
    data:
      String(
        tx.filtroData || ''
      ).trim(),
    dataInicio:
      String(
        tx.filtroDataInicio || ''
      ).trim(),
    dataFim:
      String(
        tx.filtroDataFim || ''
      ).trim()
  };
}

function resolverCategoriaEdicaoV12_(
  referencia,
  context
) {
  const ref =
    normalizarTexto_(
      referencia
    );

  if (!ref) {
    return {
      ok: false,
      mensagem:
        'Nova categoria nao informada.'
    };
  }

  const categorias =
    (
      context &&
      context.categories
        ? context.categories
        : []
    );

  const matches =
    categorias.filter(
      categoria =>
        normalizarTexto_(
          categoria
        ) === ref
    );

  if (
    matches.length === 1
  ) {
    return {
      ok: true,
      categoria:
        matches[0]
    };
  }

  return {
    ok: false,
    mensagem:
      'A categoria "' +
      referencia +
      '" nao foi encontrada entre as categorias cadastradas.'
  };
}

function resolverMeioPagamentoEdicaoV12_(
  referencia
) {
  const permitidos = [
    'Pix',
    'Debito',
    'Credito',
    'Dinheiro',
    'Boleto',
    'Transferencia',
    'Outro',
    'Nao informado'
  ];

  const ref =
    normalizarTexto_(
      referencia
    );

  const match =
    permitidos.find(
      item =>
        normalizarTexto_(
          item
        ) === ref
    );

  return match || '';
}

function construirAtualizacoesEdicaoV12_(
  tx,
  transacao,
  context
) {
  const updates = {};
  if (String(tx.novoFavorecido || '').trim()) updates.favorecido = String(tx.novoFavorecido).trim().slice(0, 200);

  const novaDescricao =
    String(
      tx.novoDescricao || ''
    ).trim();

  if (novaDescricao) {
    updates.descricao =
      novaDescricao;
  }

  const novaCategoria =
    String(
      tx.novaCategoria || ''
    ).trim();

  if (novaCategoria) {
    const categoria =
      resolverCategoriaEdicaoV12_(
        novaCategoria,
        context
      );

    if (!categoria.ok) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem:
          categoria.mensagem
      };
    }

    updates.categoria =
      categoria.categoria;
  }

  const novoValor =
    Number(
      tx.novoValor || 0
    );

  if (
    Number.isFinite(
      novoValor
    ) &&
    novoValor > 0
  ) {
    updates.valor =
      Math.round(
        novoValor * 100
      ) / 100;
  }

  const novaConta =
    String(
      tx.novaConta || ''
    ).trim();

  if (novaConta) {
    const conta =
      localizarContaDetalhada_(
        novaConta,
        context &&
        context.accountDetails
          ? context.accountDetails
          : []
      );

    if (!conta.ok) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem:
          'Nao foi possivel usar a nova conta: ' +
          conta.mensagem
      };
    }

    updates.conta =
      conta.conta.nome;
  }

  const novoMeioRaw =
    String(
      tx.novoMeioPagamento || ''
    ).trim();

  if (
    novoMeioRaw &&
    normalizarTexto_(
      novoMeioRaw
    ) !==
      'nao informado'
  ) {
    const novoMeio =
      resolverMeioPagamentoEdicaoV12_(
        novoMeioRaw
      );

    if (!novoMeio) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem:
          'Meio de pagamento invalido para edicao.'
      };
    }

    updates.meioPagamento =
      novoMeio;
  }

  const novaObservacao =
    String(
      tx.novaObservacao || ''
    ).trim();

  if (novaObservacao) {
    updates.observacao =
      novaObservacao;
  }

  const atuais = {
    favorecido: transacao.favorecido || '',
    descricao:
      String(
        transacao.descricao || ''
      ),
    categoria:
      String(
        transacao.categoria || ''
      ),
    valor:
      Number(
        transacao.valor || 0
      ),
    conta:
      String(
        transacao.conta || ''
      ),
    meioPagamento:
      String(
        transacao.meioPagamento || ''
      ),
    observacao:
      String(
        transacao.observacao || ''
      )
  };

  Object.keys(
    updates
  ).forEach(
    key => {
      let igual = false;

      if (key === 'valor') {
        igual =
          dinheiroParaCentavosV12_(
            updates[key]
          ) ===
          dinheiroParaCentavosV12_(
            atuais[key]
          );
      } else {
        igual =
          String(
            updates[key]
          ) ===
          String(
            atuais[key]
          );
      }

      if (igual) {
        delete updates[key];
      }
    }
  );

  return {
    ok: true,
    updates: updates
  };
}

function validarTransacaoEditavelV12_(
  transacao,
  updates
) {
  if (
    !transacao ||
    !transacao.id
  ) {
    return {
      ok: false,
      mensagem:
        'Transacao invalida para edicao.'
    };
  }

  const parcelas =
    Math.max(
      1,
      Number(
        transacao.parcelas || 1
      )
    );

  if (
    parcelas > 1 ||
    String(
      transacao
        .grupoParcelamento || ''
    ).trim()
  ) {
    return {
      ok: false,
      mensagem:
        'Compras parceladas ainda nao podem ser editadas na Fase 1.2. Nenhuma alteracao foi realizada.'
    };
  }

  const atualCredito =
    normalizarTexto_(
      transacao
        .meioPagamento
    ) === 'credito';

  if (
    atualCredito &&
    (
      Object.prototype
        .hasOwnProperty
        .call(
          updates,
          'conta'
        ) ||
      (
        Object.prototype
          .hasOwnProperty
          .call(
            updates,
            'meioPagamento'
          ) &&
        normalizarTexto_(
          updates
            .meioPagamento
        ) !==
          'credito'
      )
    )
  ) {
    return {
      ok: false,
      mensagem:
        'Nesta fase, compras simples no credito podem ter descricao, categoria, valor ou observacao corrigidos, mas conta/meio de pagamento nao podem ser alterados.'
    };
  }

  if (
    !atualCredito &&
    Object.prototype
      .hasOwnProperty
      .call(
        updates,
        'meioPagamento'
      ) &&
    normalizarTexto_(
      updates
        .meioPagamento
    ) === 'credito'
  ) {
    return {
      ok: false,
      mensagem:
        'Converter uma transacao existente para credito exige recalculo de fatura e nao esta habilitado na Fase 1.2.'
    };
  }

  const meioFinal =
    Object.prototype
      .hasOwnProperty
      .call(
        updates,
        'meioPagamento'
      )
      ? updates
          .meioPagamento
      : transacao
          .meioPagamento;

  const contaFinal =
    Object.prototype
      .hasOwnProperty
      .call(
        updates,
        'conta'
      )
      ? updates.conta
      : transacao.conta;

  if (
    normalizarTexto_(
      meioFinal
    ) === 'pix' &&
    (
      !String(
        contaFinal || ''
      ).trim() ||
      normalizarTexto_(
        contaFinal
      ) ===
        'nao informado'
    )
  ) {
    return {
      ok: false,
      mensagem:
        'Uma transacao Pix precisa manter uma conta identificada.'
    };
  }

  return {
    ok: true
  };
}

function aplicarUpdatesSnapshotV12_(
  snapshot,
  updates
) {
  const result =
    Object.assign(
      {},
      snapshot
    );

  Object.keys(
    updates || {}
  ).forEach(
    key => {
      result[key] =
        updates[key];
    }
  );

  return result;
}

function formatarResumoTransacaoV12_(
  transacao
) {
  return [
    'Favorecido: ' + String(transacao.favorecido || '(não informado)'),
    'Data: ' +
      formatarDataBR_(
        transacao.data
      ),
    'Descricao: ' +
      String(
        transacao.descricao || ''
      ),
    'Categoria: ' +
      String(
        transacao.categoria || ''
      ),
    'Valor: ' +
      formatarBRL_(
        transacao.valor
      ),
    'Conta: ' +
      String(
        transacao.conta || ''
      ),
    'Pagamento: ' +
      String(
        transacao
          .meioPagamento || ''
      )
  ].join(
    ' · '
  );
}

function formatarCandidatoEdicaoV12_(
  transacao
) {
  return [
    formatarDataBR_(
      transacao.data
    ),
    String(
      transacao.descricao || ''
    ),
    formatarBRL_(
      transacao.valor
    ),
    String(
      transacao.categoria || ''
    ),
    String(
      transacao.conta || ''
    )
  ]
    .filter(Boolean)
    .join(' · ');
}

function formatarAlteracoesEdicaoV12_(
  transacao,
  updates
) {
  const labels = {
    favorecido: 'Favorecido',
    descricao:
      'Descricao',
    categoria:
      'Categoria',
    valor:
      'Valor',
    conta:
      'Conta',
    meioPagamento:
      'Pagamento',
    observacao:
      'Observacao'
  };

  const atual = {
    favorecido: transacao.favorecido || '',
    descricao:
      transacao.descricao,
    categoria:
      transacao.categoria,
    valor:
      transacao.valor,
    conta:
      transacao.conta,
    meioPagamento:
      transacao.meioPagamento,
    observacao:
      transacao.observacao
  };

  return Object.keys(
    updates || {}
  )
    .map(key => {
      const antes =
        key === 'valor'
          ? formatarBRL_(
              atual[key]
            )
          : String(
              atual[key] || ''
            );

      const depois =
        key === 'valor'
          ? formatarBRL_(
              updates[key]
            )
          : String(
              updates[key] || ''
            );

      return (
        labels[key] +
        ': ' +
        antes +
        ' -> ' +
        depois
      );
    })
    .join(' · ');
}

function salvarEdicaoTransacaoPendente_(
  acao
) {
  // Mantem apenas uma mutacao sensivel pendente por usuario.
  limparAcaoAssinaturaPendente_();
  limparExclusaoTransacaoPendente_();
  limparDesfazerOperacaoPendente_();

  PropertiesService
    .getUserProperties()
    .setProperty(
      'FINANCE_AI_PENDING_TRANSACTION_EDIT',
      JSON.stringify(
        acao
      )
    );
}

function obterEdicaoTransacaoPendente_() {
  const props =
    PropertiesService
      .getUserProperties();

  const raw =
    props.getProperty(
      'FINANCE_AI_PENDING_TRANSACTION_EDIT'
    );

  if (!raw) {
    return null;
  }

  try {
    const acao =
      JSON.parse(
        raw
      );

    const idade =
      Date.now() -
      Number(
        acao.criadoEm || 0
      );

    if (
      !Number.isFinite(
        idade
      ) ||
      idade >
        15 * 60 * 1000
    ) {
      props.deleteProperty(
        'FINANCE_AI_PENDING_TRANSACTION_EDIT'
      );

      return null;
    }

    return acao;
  } catch (e) {
    props.deleteProperty(
      'FINANCE_AI_PENDING_TRANSACTION_EDIT'
    );

    return null;
  }
}

function limparEdicaoTransacaoPendente_() {
  PropertiesService
    .getUserProperties()
    .deleteProperty(
      'FINANCE_AI_PENDING_TRANSACTION_EDIT'
    );
}

function prepararEdicaoTransacao_(
  tx,
  textoOriginal,
  context,
  contextoExecucao
) {
  const filtros =
    filtrosEdicaoTransacaoV12_(
      tx
    );

  const resolucao =
    resolverTransacaoUnica_(
      filtros
    );

  if (
    resolucao.status ===
      'nao_encontrada'
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Nao encontrei uma transacao que corresponda ao pedido. Informe mais detalhes, como descricao, data, valor, conta ou categoria.'
    };
  }

  if (
    resolucao.status ===
      'ambiguo'
  ) {
    const candidatos =
      (resolucao.candidatos || [])
        .slice(
          0,
          5
        )
        .map(
          (item, index) =>
            (
              (index + 1) +
              ') ' +
              formatarCandidatoEdicaoV12_(
                item
              )
            )
        )
        .join('\n');

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Encontrei ' +
        resolucao.quantidade +
        ' lancamentos possiveis. Nao vou escolher automaticamente.\n\n' +
        candidatos +
        '\n\nInforme mais detalhes para identificar apenas um lancamento.'
    };
  }

  const transacao =
    resolucao.transacao;

  const updatesResult =
    construirAtualizacoesEdicaoV12_(
      tx,
      transacao,
      context
    );

  if (
    !updatesResult.ok
  ) {
    return {
      ok: false,
      precisaRevisao:
        updatesResult
          .precisaRevisao ===
          true,
      mensagem:
        updatesResult
          .mensagem
    };
  }

  const updates =
    updatesResult.updates;

  if (
    !Object.keys(
      updates
    ).length
  ) {
    return {
      ok: true,
      mensagem:
        'O lancamento ja possui os valores informados. Nenhuma alteracao foi necessaria.'
    };
  }

  const editavel =
    validarTransacaoEditavelV12_(
      transacao,
      updates
    );

  if (!editavel.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        editavel.mensagem
    };
  }

  const antes =
    snapshotTransacaoV12_(
      transacao
    );

  const depois =
    aplicarUpdatesSnapshotV12_(
      antes,
      updates
    );

  const exec =
    normalizarContextoExecucaoV12_(
      contextoExecucao
    );

  salvarEdicaoTransacaoPendente_({
    tipo:
      'EditarTransacao',
    registroId:
      transacao.id,
    antes:
      antes,
    depois:
      depois,
    updates:
      updates,
    textoOriginal:
      String(
        textoOriginal || ''
      ),
    origem:
      exec.origem,
    requestId:
      exec.requestId,
    sessionId:
      exec.sessionId,
    criadoEm:
      Date.now()
  });

  return {
    ok: false,
    precisaConfirmacao: true,
    mensagem:
      'Encontrei este lancamento:\n\n' +
      formatarResumoTransacaoV12_(
        transacao
      ) +
      '\n\nAlteracao solicitada:\n' +
      formatarAlteracoesEdicaoV12_(
        transacao,
        updates
      ) +
      '\n\nConfirma a alteracao?'
  };
}

function escreverUpdatesTransacaoV12_(
  sheet,
  transacao,
  updates
) {
  const schema =
    cabecalhoTransacoesV12_(
      sheet
    );

  const colunas = {
    favorecido: 'Favorecido',
    descricao:
      'Descricao',
    categoria:
      'Categoria',
    valor:
      'Valor',
    conta:
      'Conta',
    meioPagamento:
      'Meio de pagamento',
    observacao:
      'Observacao'
  };

  Object.keys(
    updates || {}
  ).forEach(key => {
    const header =
      colunas[key];

    if (!header) {
      throw new Error(
        'Campo de edicao nao permitido: ' +
        key
      );
    }

    const index =
      schema.map[
        limparEspacosTextoV12_(
          header
        )
      ];

    if (
      index === undefined
    ) {
      throw new Error(
        'Coluna "' +
        header +
        '" nao encontrada na aba Transacoes.'
      );
    }

    sheet
      .getRange(
        transacao._linha,
        index + 1
      )
      .setValue(
        key === 'favorecido' ? safeText_(updates[key]) : updates[key]
      );
  });

  formatarLinhaTransacao_(
    sheet,
    transacao._linha
  );
}

function executarEdicaoTransacaoPendente_(
  acao,
  contextoConfirmacao
) {
  if (
    !acao ||
    acao.tipo !==
      'EditarTransacao' ||
    !acao.registroId
  ) {
    limparEdicaoTransacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A confirmacao de edicao e invalida ou expirou.'
    };
  }

  const resolucao =
    resolverTransacaoUnica_({
      id:
        acao.registroId
    });

  if (
    resolucao.status !==
      'encontrada'
  ) {
    limparEdicaoTransacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A transacao da confirmacao nao foi encontrada. Nenhuma alteracao foi realizada.'
    };
  }

  const atual =
    resolucao.transacao;

  const snapshotAtual =
    snapshotTransacaoV12_(
      atual
    );

  if (
    JSON.stringify(
      snapshotAtual
    ) !==
    JSON.stringify(
      acao.antes
    )
  ) {
    limparEdicaoTransacaoPendente_();

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'O lancamento mudou depois da solicitacao de edicao. Por seguranca, a alteracao foi cancelada. Faca o pedido novamente.'
    };
  }

  const updates =
    acao.updates || {};

  const editavel =
    validarTransacaoEditavelV12_(
      atual,
      updates
    );

  if (!editavel.ok) {
    limparEdicaoTransacaoPendente_();

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        editavel.mensagem
    };
  }

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!sheet) {
    limparEdicaoTransacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A aba Transacoes nao existe.'
    };
  }

  const schema =
    cabecalhoTransacoesV12_(
      sheet
    );

  const rawAntes =
    sheet
      .getRange(
        atual._linha,
        1,
        1,
        schema.lastColumn
      )
      .getValues()[0];

  let auditoria = null;

  try {
    escreverUpdatesTransacaoV12_(
      sheet,
      atual,
      updates
    );

    SpreadsheetApp.flush();

    const depoisResolvido =
      resolverTransacaoUnica_({
        id:
          acao.registroId
      });

    if (
      depoisResolvido.status !==
        'encontrada'
    ) {
      throw new Error(
        'Nao foi possivel reler a transacao depois da edicao.'
      );
    }

    const depois =
      snapshotTransacaoV12_(
        depoisResolvido
          .transacao
      );

    auditoria =
      registrarAuditoria_({
        operacao:
          'EditarTransacao',
        entidade:
          'Transacao',
        registroId:
          acao.registroId,
        antes:
          acao.antes,
        depois:
          depois,
        textoOriginal:
          acao.textoOriginal,
        origem:
          acao.origem ||
          (
            contextoConfirmacao &&
            contextoConfirmacao
              .origem
          ) ||
          'apps-script',
        requestId:
          acao.requestId ||
          '',
        sessionId:
          acao.sessionId ||
          ''
      });
  } catch (e) {
    try {
      sheet
        .getRange(
          atual._linha,
          1,
          1,
          schema.lastColumn
        )
        .setValues([
          rawAntes
        ]);

      formatarLinhaTransacao_(
        sheet,
        atual._linha
      );

      SpreadsheetApp.flush();
    } catch (
      rollbackError
    ) {
      console.error(
        'Falha no rollback da edicao: ' +
        rollbackError
      );
    }

    limparEdicaoTransacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A edicao nao foi concluida e o lancamento foi restaurado. Detalhe: ' +
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    };
  }

  limparEdicaoTransacaoPendente_();

  let resumoAtualizado =
    true;

  let avisoResumo =
    '';

  try {
    atualizarResumoFinanceiro_();
  } catch (e) {
    resumoAtualizado =
      false;

    avisoResumo =
      ' A transacao foi alterada e auditada, mas os resumos nao puderam ser atualizados automaticamente. Execute "Atualizar resumos financeiros".';

    console.error(
      'Falha ao atualizar resumos apos edicao: ' +
      e
    );
  }

  const depoisFinal =
    resolverTransacaoUnica_({
      id:
        acao.registroId
    });

  const transacaoFinalEditada =
    depoisFinal.status ===
      'encontrada'
      ? snapshotTransacaoV12_(
          depoisFinal
            .transacao
        )
      : acao.depois;

  const dicaRegraV127 =
    sugerirRegraAposEdicaoCategoriaV127_(
      acao.antes,
      transacaoFinalEditada,
      getFinanceContext_()
    );

  return {
    ok: true,
    mensagem:
      'Transacao alterada com sucesso.' +
      avisoResumo +
      (dicaRegraV127 ? ' ' + dicaRegraV127 : ''),
    transacao: transacaoFinalEditada,
    auditoriaId:
      auditoria
        ? auditoria.id
        : '',
    resumosAtualizados:
      resumoAtualizado
  };
}


function filtrosExclusaoTransacaoV12_(tx) {
  return filtrosEdicaoTransacaoV12_(
    tx
  );
}

function validarTransacaoExcluivelV12_(
  transacao
) {
  if (
    !transacao ||
    !transacao.id
  ) {
    return {
      ok: false,
      mensagem:
        'Transacao invalida para exclusao.'
    };
  }

  const parcelas =
    Math.max(
      1,
      Number(
        transacao.parcelas || 1
      )
    );

  if (
    parcelas > 1 ||
    String(
      transacao
        .grupoParcelamento || ''
    ).trim()
  ) {
    return {
      ok: false,
      mensagem:
        'Compras parceladas ainda nao podem ser excluidas na Fase 1.3. Nenhum lancamento foi removido.'
    };
  }

  if (
    normalizarTexto_(
      transacao.tipo
    ) ===
      'transferencia'
  ) {
    return {
      ok: false,
      mensagem:
        'Transferencias nao podem ser excluidas pela operacao ExcluirTransacao porque possuem registro proprio.'
    };
  }

  return {
    ok: true
  };
}

function salvarExclusaoTransacaoPendente_(
  acao
) {
  // Apenas uma mutacao sensivel pode ficar pendente por usuario.
  limparEdicaoTransacaoPendente_();
  limparAcaoAssinaturaPendente_();
  limparDesfazerOperacaoPendente_();

  PropertiesService
    .getUserProperties()
    .setProperty(
      'FINANCE_AI_PENDING_TRANSACTION_DELETE',
      JSON.stringify(
        acao
      )
    );
}

function obterExclusaoTransacaoPendente_() {
  const props =
    PropertiesService
      .getUserProperties();

  const raw =
    props.getProperty(
      'FINANCE_AI_PENDING_TRANSACTION_DELETE'
    );

  if (!raw) {
    return null;
  }

  try {
    const acao =
      JSON.parse(
        raw
      );

    const idade =
      Date.now() -
      Number(
        acao.criadoEm || 0
      );

    if (
      !Number.isFinite(
        idade
      ) ||
      idade >
        15 * 60 * 1000
    ) {
      props.deleteProperty(
        'FINANCE_AI_PENDING_TRANSACTION_DELETE'
      );

      return null;
    }

    return acao;
  } catch (e) {
    props.deleteProperty(
      'FINANCE_AI_PENDING_TRANSACTION_DELETE'
    );

    return null;
  }
}

function limparExclusaoTransacaoPendente_() {
  PropertiesService
    .getUserProperties()
    .deleteProperty(
      'FINANCE_AI_PENDING_TRANSACTION_DELETE'
    );
}

function prepararExclusaoTransacao_(
  tx,
  textoOriginal,
  contextoExecucao
) {
  const filtros =
    filtrosExclusaoTransacaoV12_(
      tx
    );

  const resolucao =
    resolverTransacaoUnica_(
      filtros
    );

  if (
    resolucao.status ===
      'nao_encontrada'
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Nao encontrei uma transacao que corresponda ao pedido de exclusao. Informe mais detalhes, como descricao, data, valor, conta ou categoria.'
    };
  }

  if (
    resolucao.status ===
      'ambiguo'
  ) {
    const candidatos =
      (resolucao.candidatos || [])
        .slice(
          0,
          5
        )
        .map(
          (item, index) =>
            (
              (index + 1) +
              ') ' +
              formatarCandidatoEdicaoV12_(
                item
              )
            )
        )
        .join('\n');

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Encontrei ' +
        resolucao.quantidade +
        ' lancamentos possiveis para exclusao. Nao vou escolher automaticamente.\n\n' +
        candidatos +
        '\n\nInforme mais detalhes para identificar apenas um lancamento.'
    };
  }

  const transacao =
    resolucao.transacao;

  const excluivel =
    validarTransacaoExcluivelV12_(
      transacao
    );

  if (!excluivel.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        excluivel.mensagem
    };
  }

  const antes =
    snapshotTransacaoV12_(
      transacao
    );

  const exec =
    normalizarContextoExecucaoV12_(
      contextoExecucao
    );

  salvarExclusaoTransacaoPendente_({
    tipo:
      'ExcluirTransacao',
    registroId:
      transacao.id,
    antes:
      antes,
    textoOriginal:
      String(
        textoOriginal || ''
      ),
    origem:
      exec.origem,
    requestId:
      exec.requestId,
    sessionId:
      exec.sessionId,
    criadoEm:
      Date.now()
  });

  return {
    ok: false,
    precisaConfirmacao: true,
    mensagem:
      'Encontrei este lancamento:\n\n' +
      formatarResumoTransacaoV12_(
        transacao
      ) +
      '\n\nEsta exclusao e permanente no ledger atual e sera registrada na Auditoria.\n\nConfirma a exclusao?'
  };
}

function restaurarLinhaExcluidaV12_(
  sheet,
  linhaOriginal,
  rawAntes,
  lastColumn
) {
  const lastRowAtual =
    sheet.getLastRow();

  let targetRow =
    linhaOriginal;

  if (
    linhaOriginal <=
    lastRowAtual
  ) {
    sheet.insertRowBefore(
      linhaOriginal
    );
  } else {
    sheet.insertRowAfter(
      Math.max(
        1,
        lastRowAtual
      )
    );

    targetRow =
      lastRowAtual + 1;
  }

  sheet
    .getRange(
      targetRow,
      1,
      1,
      lastColumn
    )
    .setValues([
      rawAntes
    ]);

  formatarLinhaTransacao_(
    sheet,
    targetRow
  );

  SpreadsheetApp.flush();

  return targetRow;
}

function executarExclusaoTransacaoPendente_(
  acao,
  contextoConfirmacao
) {
  if (
    !acao ||
    acao.tipo !==
      'ExcluirTransacao' ||
    !acao.registroId
  ) {
    limparExclusaoTransacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A confirmacao de exclusao e invalida ou expirou.'
    };
  }

  const resolucao =
    resolverTransacaoUnica_({
      id:
        acao.registroId
    });

  if (
    resolucao.status !==
      'encontrada'
  ) {
    limparExclusaoTransacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A transacao da confirmacao nao foi encontrada. Nenhuma exclusao foi realizada.'
    };
  }

  const atual =
    resolucao.transacao;

  const snapshotAtual =
    snapshotTransacaoV12_(
      atual
    );

  if (
    JSON.stringify(
      snapshotAtual
    ) !==
    JSON.stringify(
      acao.antes
    )
  ) {
    limparExclusaoTransacaoPendente_();

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'O lancamento mudou depois da solicitacao de exclusao. Por seguranca, a exclusao foi cancelada. Faca o pedido novamente.'
    };
  }

  const excluivel =
    validarTransacaoExcluivelV12_(
      atual
    );

  if (!excluivel.ok) {
    limparExclusaoTransacaoPendente_();

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        excluivel.mensagem
    };
  }

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!sheet) {
    limparExclusaoTransacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A aba Transacoes nao existe.'
    };
  }

  const schema =
    cabecalhoTransacoesV12_(
      sheet
    );

  const linhaOriginal =
    atual._linha;

  const rawAntes =
    sheet
      .getRange(
        linhaOriginal,
        1,
        1,
        schema.lastColumn
      )
      .getValues()[0];

  let auditoria = null;

  try {
    sheet.deleteRow(
      linhaOriginal
    );

    SpreadsheetApp.flush();

    const depoisExclusao =
      resolverTransacaoUnica_({
        id:
          acao.registroId
      });

    if (
      depoisExclusao.status !==
        'nao_encontrada'
    ) {
      throw new Error(
        'A transacao ainda foi encontrada depois da exclusao.'
      );
    }

    auditoria =
      registrarAuditoria_({
        operacao:
          'ExcluirTransacao',
        entidade:
          'Transacao',
        registroId:
          acao.registroId,
        antes:
          acao.antes,
        depois:
          null,
        textoOriginal:
          acao.textoOriginal,
        origem:
          acao.origem ||
          (
            contextoConfirmacao &&
            contextoConfirmacao
              .origem
          ) ||
          'apps-script',
        requestId:
          acao.requestId ||
          '',
        sessionId:
          acao.sessionId ||
          ''
      });
  } catch (e) {
    try {
      const existeDepoisErro =
        resolverTransacaoUnica_({
          id:
            acao.registroId
        });

      if (
        existeDepoisErro.status ===
          'nao_encontrada'
      ) {
        restaurarLinhaExcluidaV12_(
          sheet,
          linhaOriginal,
          rawAntes,
          schema.lastColumn
        );
      }
    } catch (
      rollbackError
    ) {
      console.error(
        'Falha no rollback da exclusao: ' +
        rollbackError
      );
    }

    limparExclusaoTransacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A exclusao nao foi concluida. O Finance AI tentou restaurar o lancamento. Detalhe: ' +
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    };
  }

  limparExclusaoTransacaoPendente_();

  let resumoAtualizado =
    true;

  let avisoResumo =
    '';

  try {
    atualizarResumoFinanceiro_();
  } catch (e) {
    resumoAtualizado =
      false;

    avisoResumo =
      ' A transacao foi excluida e auditada, mas os resumos nao puderam ser atualizados automaticamente. Execute "Atualizar resumos financeiros".';

    console.error(
      'Falha ao atualizar resumos apos exclusao: ' +
      e
    );
  }

  return {
    ok: true,
    mensagem:
      'Transacao excluida com sucesso.' +
      avisoResumo,
    transacaoExcluida:
      acao.antes,
    auditoriaId:
      auditoria
        ? auditoria.id
        : '',
    resumosAtualizados:
      resumoAtualizado
  };
}



// ===================================================================
// FINANCE AI LITE v1.2 - FASE 1.4
// Desfazer ultima operacao reversivel com confirmacao + auditoria
// ===================================================================

function booleanoAuditoriaV12_(
  value
) {
  if (value === true) {
    return true;
  }

  return (
    normalizarTexto_(
      value
    ) ===
    'true'
  );
}

function parseSnapshotAuditoriaV12_(
  value
) {
  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return null;
  }

  if (
    typeof value ===
    'object'
  ) {
    return value;
  }

  try {
    return JSON.parse(
      String(value)
    );
  } catch (e) {
    return {
      __invalido: true
    };
  }
}

function mapearLinhaAuditoriaV12_(
  row,
  rowNumber
) {
  return {
    id:
      String(
        row[0] || ''
      ),
    data:
      row[1],
    operacao:
      String(
        row[2] || ''
      ),
    entidade:
      String(
        row[3] || ''
      ),
    registroId:
      String(
        row[4] || ''
      ),
    antes:
      parseSnapshotAuditoriaV12_(
        row[5]
      ),
    depois:
      parseSnapshotAuditoriaV12_(
        row[6]
      ),
    textoOriginal:
      String(
        row[7] || ''
      ),
    origem:
      String(
        row[8] || ''
      ),
    requestId:
      String(
        row[9] || ''
      ),
    sessionId:
      String(
        row[10] || ''
      ),
    registradoEm:
      row[11],
    desfeito:
      booleanoAuditoriaV12_(
        row[12]
      ),
    desfeitoEm:
      row[13],
    _linha:
      rowNumber
  };
}

function obterAuditoriaPorIdV12_(
  auditId
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.AUDIT
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return null;
  }

  const values =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        14
      )
      .getValues();

  for (
    let index =
      values.length - 1;
    index >= 0;
    index--
  ) {
    if (
      String(
        values[index][0] || ''
      ) ===
      String(
        auditId || ''
      )
    ) {
      return mapearLinhaAuditoriaV12_(
        values[index],
        index + 2
      );
    }
  }

  return null;
}

function auditoriaReversivelV12_(
  audit
) {
  if (
    !audit ||
    audit.desfeito ===
      true ||
    normalizarTexto_(
      audit.entidade
    ) !==
      'transacao'
  ) {
    return false;
  }

  const operacao =
    String(
      audit.operacao || ''
    );

  return (
    operacao ===
      'EditarTransacao' ||
    operacao ===
      'ExcluirTransacao'
  );
}

function obterUltimaAuditoriaReversivelV12_(
  opcoes
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.AUDIT
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return null;
  }

  const values =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        14
      )
      .getValues();

  const origemFiltro =
    opcoes &&
    opcoes.origem
      ? normalizarTexto_(
          opcoes.origem
        )
      : '';

  for (
    let index =
      values.length - 1;
    index >= 0;
    index--
  ) {
    const audit =
      mapearLinhaAuditoriaV12_(
        values[index],
        index + 2
      );

    if (
      !auditoriaReversivelV12_(
        audit
      )
    ) {
      continue;
    }

    if (
      origemFiltro &&
      normalizarTexto_(
        audit.origem
      ) !==
        origemFiltro
    ) {
      continue;
    }

    return audit;
  }

  return null;
}

function marcarAuditoriaDesfeitaV12_(
  auditId,
  desfeito,
  dataDesfeito
) {
  const audit =
    obterAuditoriaPorIdV12_(
      auditId
    );

  if (!audit) {
    throw new Error(
      'Registro de Auditoria nao encontrado: ' +
      auditId
    );
  }

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.AUDIT
    );

  sheet
    .getRange(
      audit._linha,
      13
    )
    .setValue(
      !!desfeito
    );

  sheet
    .getRange(
      audit._linha,
      14
    )
    .setValue(
      desfeito
        ? (
            dataDesfeito instanceof Date
              ? dataDesfeito
              : new Date()
          )
        : ''
    );

  SpreadsheetApp.flush();

  return obterAuditoriaPorIdV12_(
    auditId
  );
}

function converterValorSnapshotTransacaoV12_(
  key,
  value
) {
  const dateKeys = new Set([
    'data',
    'registradoEm',
    'dataCompra'
  ]);

  if (
    !dateKeys.has(
      key
    )
  ) {
    return (
      value === null ||
      value === undefined
        ? ''
        : value
    );
  }

  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  if (
    value instanceof Date
  ) {
    return new Date(
      value.getTime()
    );
  }

  const date =
    new Date(
      String(value)
    );

  if (
    !isNaN(
      date.getTime()
    )
  ) {
    return date;
  }

  const civil =
    chaveDataCivilV12_(
      value
    );

  if (civil) {
    return parseIsoDate_(
      civil
    );
  }

  throw new Error(
    'Data invalida no snapshot de transacao: ' +
    key
  );
}

function construirLinhaPorSnapshotV12_(
  sheet,
  snapshot,
  baseRow
) {
  const schema =
    cabecalhoTransacoesV12_(
      sheet
    );

  const row =
    Array.isArray(
      baseRow
    )
      ? baseRow.slice(
          0,
          schema.lastColumn
        )
      : new Array(
          schema.lastColumn
        ).fill('');

  while (
    row.length <
    schema.lastColumn
  ) {
    row.push('');
  }

  const fields = {
    favorecido: 'Favorecido',
    id:
      'ID',
    data:
      'Data',
    tipo:
      'Tipo',
    descricao:
      'Descricao',
    categoria:
      'Categoria',
    valor:
      'Valor',
    conta:
      'Conta',
    meioPagamento:
      'Meio de pagamento',
    cartao:
      'Cartao',
    parcelas:
      'Parcelas',
    observacao:
      'Observacao',
    textoOriginal:
      'Texto original',
    registradoEm:
      'Registrado em',
    parcelaAtual:
      'Parcela atual',
    grupoParcelamento:
      'Grupo parcelamento',
    dataCompra:
      'Data da compra'
  };

  Object.keys(
    fields
  ).forEach(key => {
    const header =
      fields[key];

    const index =
      schema.map[
        limparEspacosTextoV12_(
          header
        )
      ];

    if (
      index === undefined
    ) {
      throw new Error(
        'Coluna "' +
        header +
        '" nao encontrada em Transacoes.'
      );
    }

    // Legacy snapshots have no favorecido; preserve a current value on undo.
    if (key === 'favorecido' && snapshot && snapshot[key] === undefined) return;
    row[index] =
      converterValorSnapshotTransacaoV12_(
        key,
        snapshot
          ? snapshot[key]
          : ''
      );
  });

  return {
    row: row,
    schema: schema
  };
}

function restaurarSnapshotEmTransacaoV12_(
  transacaoAtual,
  snapshot
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!sheet) {
    throw new Error(
      'A aba Transacoes nao existe.'
    );
  }

  const schema =
    cabecalhoTransacoesV12_(
      sheet
    );

  const rawAtual =
    sheet
      .getRange(
        transacaoAtual._linha,
        1,
        1,
        schema.lastColumn
      )
      .getValues()[0];

  const built =
    construirLinhaPorSnapshotV12_(
      sheet,
      snapshot,
      rawAtual
    );

  sheet
    .getRange(
      transacaoAtual._linha,
      1,
      1,
      built.schema.lastColumn
    )
    .setValues([
      built.row
    ]);

  formatarLinhaTransacao_(
    sheet,
    transacaoAtual._linha
  );

  SpreadsheetApp.flush();

  return {
    linha:
      transacaoAtual._linha,
    rawAnterior:
      rawAtual,
    lastColumn:
      built.schema.lastColumn
  };
}

function restaurarTransacaoExcluidaPorSnapshotV12_(
  snapshot
) {
  const id =
    String(
      snapshot &&
      snapshot.id || ''
    );

  if (!id) {
    throw new Error(
      'Snapshot de exclusao sem ID.'
    );
  }

  const existente =
    resolverTransacaoUnica_({
      id: id
    });

  if (
    existente.status !==
      'nao_encontrada'
  ) {
    throw new Error(
      'Ja existe uma transacao com o mesmo ID. O desfazer foi bloqueado.'
    );
  }

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!sheet) {
    throw new Error(
      'A aba Transacoes nao existe.'
    );
  }

  const built =
    construirLinhaPorSnapshotV12_(
      sheet,
      snapshot,
      null
    );

  sheet.appendRow(
    built.row
  );

  const row =
    sheet.getLastRow();

  formatarLinhaTransacao_(
    sheet,
    row
  );

  SpreadsheetApp.flush();

  return {
    linha: row,
    registroId: id
  };
}

function validarAuditoriaParaDesfazerV12_(
  audit
) {
  if (
    !audit ||
    !auditoriaReversivelV12_(
      audit
    )
  ) {
    return {
      ok: false,
      mensagem:
        'Nao existe uma operacao reversivel disponivel.'
    };
  }

  if (
    !audit.registroId
  ) {
    return {
      ok: false,
      mensagem:
        'A Auditoria reversivel nao possui Registro ID.'
    };
  }

  if (
    !audit.antes ||
    audit.antes.__invalido
  ) {
    return {
      ok: false,
      mensagem:
        'O snapshot Antes da Auditoria esta invalido e nao pode ser restaurado.'
    };
  }

  if (
    audit.operacao ===
      'EditarTransacao'
  ) {
    if (
      !audit.depois ||
      audit.depois.__invalido
    ) {
      return {
        ok: false,
        mensagem:
          'O snapshot Depois da edicao esta invalido.'
      };
    }

    const atual =
      resolverTransacaoUnica_({
        id:
          audit.registroId
      });

    if (
      atual.status !==
        'encontrada'
    ) {
      return {
        ok: false,
        mensagem:
          'A transacao editada nao existe mais. O desfazer foi bloqueado.'
      };
    }

    const snapshotAtual =
      snapshotTransacaoV12_(
        atual.transacao
      );

    if (
      JSON.stringify(
        snapshotAtual
      ) !==
      JSON.stringify(
        audit.depois
      )
    ) {
      return {
        ok: false,
        mensagem:
          'A transacao mudou depois da operacao auditada. Por seguranca, o desfazer foi bloqueado.'
      };
    }

    return {
      ok: true,
      transacao:
        atual.transacao,
      estadoAtual:
        snapshotAtual,
      estadoRestaurado:
        audit.antes
    };
  }

  if (
    audit.operacao ===
      'ExcluirTransacao'
  ) {
    const atual =
      resolverTransacaoUnica_({
        id:
          audit.registroId
      });

    if (
      atual.status !==
        'nao_encontrada'
    ) {
      return {
        ok: false,
        mensagem:
          'Ja existe uma transacao com o ID do lancamento excluido. O desfazer foi bloqueado.'
      };
    }

    return {
      ok: true,
      transacao: null,
      estadoAtual: null,
      estadoRestaurado:
        audit.antes
    };
  }

  return {
    ok: false,
    mensagem:
      'Tipo de Auditoria nao suportado para desfazer.'
  };
}

function salvarDesfazerOperacaoPendente_(
  acao
) {
  limparEdicaoTransacaoPendente_();
  limparExclusaoTransacaoPendente_();
  limparAcaoAssinaturaPendente_();

  PropertiesService
    .getUserProperties()
    .setProperty(
      'FINANCE_AI_PENDING_UNDO',
      JSON.stringify(
        acao
      )
    );
}

function obterDesfazerOperacaoPendente_() {
  const props =
    PropertiesService
      .getUserProperties();

  const raw =
    props.getProperty(
      'FINANCE_AI_PENDING_UNDO'
    );

  if (!raw) {
    return null;
  }

  try {
    const acao =
      JSON.parse(
        raw
      );

    const idade =
      Date.now() -
      Number(
        acao.criadoEm || 0
      );

    if (
      !Number.isFinite(
        idade
      ) ||
      idade >
        15 * 60 * 1000
    ) {
      props.deleteProperty(
        'FINANCE_AI_PENDING_UNDO'
      );

      return null;
    }

    return acao;
  } catch (e) {
    props.deleteProperty(
      'FINANCE_AI_PENDING_UNDO'
    );

    return null;
  }
}

function limparDesfazerOperacaoPendente_() {
  PropertiesService
    .getUserProperties()
    .deleteProperty(
      'FINANCE_AI_PENDING_UNDO'
    );
}

function prepararDesfazerOperacao_(
  textoOriginal,
  contextoExecucao
) {
  const audit =
    obterUltimaAuditoriaReversivelV12_();

  if (!audit) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Nao existe nenhuma edicao ou exclusao de transacao disponivel para desfazer.'
    };
  }

  const validacao =
    validarAuditoriaParaDesfazerV12_(
      audit
    );

  if (!validacao.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        validacao.mensagem
    };
  }

  const exec =
    normalizarContextoExecucaoV12_(
      contextoExecucao
    );

  salvarDesfazerOperacaoPendente_({
    tipo:
      'DesfazerOperacao',
    auditoriaId:
      audit.id,
    operacaoOriginal:
      audit.operacao,
    registroId:
      audit.registroId,
    antesUndo:
      validacao.estadoAtual,
    depoisUndo:
      validacao.estadoRestaurado,
    textoOriginal:
      String(
        textoOriginal || ''
      ),
    origem:
      exec.origem,
    requestId:
      exec.requestId,
    sessionId:
      exec.sessionId,
    criadoEm:
      Date.now()
  });

  const resumo =
    validacao.estadoAtual ||
    validacao.estadoRestaurado;

  const acaoTexto =
    audit.operacao ===
      'EditarTransacao'
      ? 'reverter a ultima edicao'
      : 'restaurar a ultima transacao excluida';

  return {
    ok: false,
    precisaConfirmacao: true,
    mensagem:
      'Ultima operacao reversivel encontrada: ' +
      audit.operacao +
      '.\n\nLancamento:\n' +
      formatarResumoTransacaoV12_(
        resumo
      ) +
      '\n\nO Finance AI vai ' +
      acaoTexto +
      '.\n\nConfirma o desfazer?'
  };
}

function executarDesfazerOperacaoPendente_(
  acao,
  contextoConfirmacao
) {
  if (
    !acao ||
    acao.tipo !==
      'DesfazerOperacao' ||
    !acao.auditoriaId
  ) {
    limparDesfazerOperacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A confirmacao de desfazer e invalida ou expirou.'
    };
  }

  const latest =
    obterUltimaAuditoriaReversivelV12_();

  if (
    !latest ||
    latest.id !==
      acao.auditoriaId
  ) {
    limparDesfazerOperacaoPendente_();

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Existe uma operacao reversivel mais recente. Por seguranca, esta confirmacao foi cancelada. Solicite "desfazer" novamente.'
    };
  }

  const audit =
    obterAuditoriaPorIdV12_(
      acao.auditoriaId
    );

  if (
    !audit ||
    audit.desfeito === true
  ) {
    limparDesfazerOperacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A operacao original ja foi desfeita ou nao esta mais disponivel.'
    };
  }

  const validacao =
    validarAuditoriaParaDesfazerV12_(
      audit
    );

  if (!validacao.ok) {
    limparDesfazerOperacaoPendente_();

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        validacao.mensagem
    };
  }

  const ss =
    getFinanceSpreadsheet_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!txSheet) {
    limparDesfazerOperacaoPendente_();

    return {
      ok: false,
      mensagem:
        'A aba Transacoes nao existe.'
    };
  }

  const dataDesfeito =
    new Date();

  let rollback = null;
  let auditoriaUndo = null;

  try {
    marcarAuditoriaDesfeitaV12_(
      audit.id,
      true,
      dataDesfeito
    );

    if (
      audit.operacao ===
        'EditarTransacao'
    ) {
      const current =
        resolverTransacaoUnica_({
          id:
            audit.registroId
        });

      if (
        current.status !==
          'encontrada'
      ) {
        throw new Error(
          'A transacao editada nao foi encontrada durante o desfazer.'
        );
      }

      const schema =
        cabecalhoTransacoesV12_(
          txSheet
        );

      const rawAtual =
        txSheet
          .getRange(
            current
              .transacao
              ._linha,
            1,
            1,
            schema.lastColumn
          )
          .getValues()[0];

      rollback = {
        tipo:
          'editar',
        linha:
          current
            .transacao
            ._linha,
        raw:
          rawAtual,
        lastColumn:
          schema.lastColumn
      };

      restaurarSnapshotEmTransacaoV12_(
        current.transacao,
        audit.antes
      );
    } else if (
      audit.operacao ===
        'ExcluirTransacao'
    ) {
      const restored =
        restaurarTransacaoExcluidaPorSnapshotV12_(
          audit.antes
        );

      rollback = {
        tipo:
          'restaurado',
        registroId:
          restored.registroId
      };
    } else {
      throw new Error(
        'Operacao original nao suportada para desfazer.'
      );
    }

    const exec =
      normalizarContextoExecucaoV12_(
        contextoConfirmacao
      );

    auditoriaUndo =
      registrarAuditoria_({
        operacao:
          'DesfazerOperacao',
        entidade:
          'Transacao',
        registroId:
          audit.registroId,
        antes:
          validacao.estadoAtual,
        depois:
          audit.antes,
        textoOriginal:
          acao.textoOriginal,
        origem:
          acao.origem ||
          exec.origem ||
          'apps-script',
        requestId:
          acao.requestId ||
          exec.requestId ||
          '',
        sessionId:
          acao.sessionId ||
          exec.sessionId ||
          ''
      });
  } catch (e) {
    try {
      if (
        rollback &&
        rollback.tipo ===
          'editar'
      ) {
        txSheet
          .getRange(
            rollback.linha,
            1,
            1,
            rollback.lastColumn
          )
          .setValues([
            rollback.raw
          ]);

        formatarLinhaTransacao_(
          txSheet,
          rollback.linha
        );
      }

      if (
        rollback &&
        rollback.tipo ===
          'restaurado'
      ) {
        removerTransacoesQaV12_([
          rollback.registroId
        ]);
      }

      marcarAuditoriaDesfeitaV12_(
        audit.id,
        false,
        null
      );

      SpreadsheetApp.flush();
    } catch (
      rollbackError
    ) {
      console.error(
        'Falha no rollback do desfazer: ' +
        rollbackError
      );
    }

    limparDesfazerOperacaoPendente_();

    return {
      ok: false,
      mensagem:
        'Nao foi possivel desfazer a operacao com seguranca. O Finance AI tentou restaurar o estado anterior. Detalhe: ' +
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    };
  }

  limparDesfazerOperacaoPendente_();

  let resumoAtualizado =
    true;

  let avisoResumo =
    '';

  try {
    atualizarResumoFinanceiro_();
  } catch (e) {
    resumoAtualizado =
      false;

    avisoResumo =
      ' A operacao foi desfeita e auditada, mas os resumos nao puderam ser atualizados automaticamente. Execute "Atualizar resumos financeiros".';

    console.error(
      'Falha ao atualizar resumos apos desfazer: ' +
      e
    );
  }

  return {
    ok: true,
    mensagem:
      'Ultima operacao desfeita com sucesso.' +
      avisoResumo,
    operacaoOriginal:
      audit.operacao,
    registroId:
      audit.registroId,
    auditoriaOriginalId:
      audit.id,
    auditoriaUndoId:
      auditoriaUndo
        ? auditoriaUndo.id
        : '',
    resumosAtualizados:
      resumoAtualizado
  };
}


function testarEdicaoTransacoesV12() {
  const ss =
    getFinanceSpreadsheet_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!txSheet) {
    throw new Error(
      'Aba Transacoes nao encontrada.'
    );
  }

  const auditSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.AUDIT
    );

  configurarAuditoria_(
    auditSheet
  );

  const fixtureIds = [];
  const auditIds = [];
  const testes = [];

  const props =
    PropertiesService
      .getUserProperties();

  const pendingKey =
    'FINANCE_AI_PENDING_TRANSACTION_EDIT';

  const pendingAnterior =
    props.getProperty(
      pendingKey
    );

  function assertF12_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id: id,
      ok: ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  const fakeContext = {
    categories: [
      'Alimentacao',
      'Transporte',
      'Outros'
    ],
    accountDetails: [
      {
        nome:
          'Conta Principal QA',
        instituicao:
          'Banco QA',
        tipo:
          'Corrente'
      },
      {
        nome:
          'Conta Reserva QA',
        instituicao:
          'Reserva QA',
        tipo:
          'Corrente'
      }
    ]
  };

  try {
    const txA =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F12-A-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        data:
          new Date(
            2026,
            8,
            11,
            10,
            0,
            0
          ),
        descricao:
          'Mercado Edicao QA Unico',
        categoria:
          'Alimentacao',
        conta:
          'Conta Principal QA',
        valor:
          45,
        meioPagamento:
          'Pix',
        registradoEm:
          new Date()
      });

    const txB =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F12-B-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        data:
          new Date(
            2026,
            8,
            10,
            11,
            0,
            0
          ),
        descricao:
          'Ambiguo Edicao QA',
        categoria:
          'Outros',
        conta:
          'Conta Principal QA',
        valor:
          30
      });

    const txC =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F12-C-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        data:
          new Date(
            2026,
            8,
            10,
            12,
            0,
            0
          ),
        descricao:
          'Ambiguo Edicao QA',
        categoria:
          'Outros',
        conta:
          'Conta Principal QA',
        valor:
          31
      });

    const txParcelada =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F12-P-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Parcelada Edicao QA (1/3)',
        valor:
          100,
        meioPagamento:
          'Credito',
        cartao:
          'Cartao QA',
        parcelas: 3,
        parcelaAtual: 1,
        grupoParcelamento:
          'QA-GRUPO-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        dataCompra:
          new Date(
            2026,
            8,
            1,
            12,
            0,
            0
          )
      });

    const txCredito =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F12-CRED-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Credito Simples Edicao QA',
        valor:
          70,
        meioPagamento:
          'Credito',
        cartao:
          'Cartao QA',
        parcelas: 1,
        parcelaAtual: 1,
        grupoParcelamento: '',
        dataCompra:
          new Date(
            2026,
            8,
            2,
            12,
            0,
            0
          )
      });

    [
      txA,
      txB,
      txC,
      txParcelada,
      txCredito
    ].forEach(tx => {
      fixtureIds.push(
        appendTransacaoQaV12_(
          txSheet,
          tx
        )
      );
    });

    SpreadsheetApp.flush();

    const preparar =
      prepararEdicaoTransacao_(
        {
          filtroId:
            txA.id,
          novoValor:
            54.90,
          novoDescricao:
            'Mercado Edicao QA Corrigido',
          novaCategoria: '',
          novaConta: '',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        'QA editar transacao',
        fakeContext,
        {
          origem:
            'QA',
          requestId:
            'QA-F12-REQ',
          sessionId:
            'QA-F12-SESSION'
        }
      );

    assertF12_(
      'T16',
      preparar
        .precisaConfirmacao ===
        true &&
      !!obterEdicaoTransacaoPendente_(),
      'edicao unica prepara confirmacao'
    );

    const antesConfirmar =
      resolverTransacaoUnica_({
        id:
          txA.id
      });

    assertF12_(
      'T17',
      antesConfirmar.status ===
        'encontrada' &&
      dinheiroParaCentavosV12_(
        antesConfirmar
          .transacao
          .valor
      ) === 4500 &&
      antesConfirmar
        .transacao
        .descricao ===
        txA.descricao,
      'nenhuma mudanca antes da confirmacao'
    );

    const confirmado =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA-CONFIRM'
        }
      );

    if (
      confirmado &&
      confirmado.auditoriaId
    ) {
      auditIds.push(
        confirmado
          .auditoriaId
      );
    }

    const depoisConfirmar =
      resolverTransacaoUnica_({
        id:
          txA.id
      });

    assertF12_(
      'T18',
      confirmado.ok === true &&
      depoisConfirmar.status ===
        'encontrada' &&
      dinheiroParaCentavosV12_(
        depoisConfirmar
          .transacao
          .valor
      ) === 5490 &&
      depoisConfirmar
        .transacao
        .descricao ===
        'Mercado Edicao QA Corrigido',
      'confirmacao aplica edicao'
    );

    const prepararCancelamento =
      prepararEdicaoTransacao_(
        {
          filtroId:
            txA.id,
          novoValor:
            60,
          novoDescricao: '',
          novaCategoria: '',
          novaConta: '',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        'QA cancelar edicao',
        fakeContext,
        {
          origem:
            'QA'
        }
      );

    const cancelado =
      processarLancamento(
        'CANCELAR',
        {
          origem:
            'QA'
        }
      );

    const depoisCancelar =
      resolverTransacaoUnica_({
        id:
          txA.id
      });

    assertF12_(
      'T19',
      prepararCancelamento
        .precisaConfirmacao ===
        true &&
      cancelado.ok === true &&
      dinheiroParaCentavosV12_(
        depoisCancelar
          .transacao
          .valor
      ) === 5490,
      'cancelamento nao altera transacao'
    );

    const ambiguo =
      prepararEdicaoTransacao_(
        {
          filtroDescricao:
            'Ambiguo Edicao QA',
          novoValor:
            35,
          novoDescricao: '',
          novaCategoria: '',
          novaConta: '',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        'QA ambiguo',
        fakeContext,
        {
          origem:
            'QA'
        }
      );

    assertF12_(
      'T20',
      ambiguo
        .precisaRevisao ===
        true &&
      normalizarTexto_(
        ambiguo.mensagem
      ).includes(
        'nao vou escolher automaticamente'
      ),
      'multiplos candidatos nao sao escolhidos'
    );

    const inexistente =
      prepararEdicaoTransacao_(
        {
          filtroId:
            'QA-INEXISTENTE-' +
            Utilities
              .getUuid(),
          novoValor:
            10,
          novoDescricao: '',
          novaCategoria: '',
          novaConta: '',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        'QA inexistente',
        fakeContext,
        {
          origem:
            'QA'
        }
      );

    assertF12_(
      'T21',
      inexistente
        .precisaRevisao ===
        true &&
      normalizarTexto_(
        inexistente.mensagem
      ).includes(
        'nao encontrei'
      ),
      'registro inexistente nao e alterado'
    );

    const parcelada =
      prepararEdicaoTransacao_(
        {
          filtroId:
            txParcelada.id,
          novoValor:
            110,
          novoDescricao: '',
          novaCategoria: '',
          novaConta: '',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        'QA parcelada',
        fakeContext,
        {
          origem:
            'QA'
        }
      );

    assertF12_(
      'T22',
      parcelada
        .precisaRevisao ===
        true &&
      normalizarTexto_(
        parcelada.mensagem
      ).includes(
        'parceladas'
      ),
      'parcelamento permanece protegido'
    );

    const creditoPermitido =
      prepararEdicaoTransacao_(
        {
          filtroId:
            txCredito.id,
          novoValor:
            75,
          novoDescricao: '',
          novaCategoria:
            'Transporte',
          novaConta: '',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        'QA credito simples',
        fakeContext,
        {
          origem:
            'QA'
        }
      );

    limparEdicaoTransacaoPendente_();

    const creditoBloqueado =
      prepararEdicaoTransacao_(
        {
          filtroId:
            txCredito.id,
          novoValor: 0,
          novoDescricao: '',
          novaCategoria: '',
          novaConta:
            'Conta Reserva QA',
          novoMeioPagamento:
            'Pix',
          novaObservacao: ''
        },
        'QA credito bloqueado',
        fakeContext,
        {
          origem:
            'QA'
        }
      );

    assertF12_(
      'T23',
      creditoPermitido
        .precisaConfirmacao ===
        true &&
      creditoBloqueado
        .precisaRevisao ===
        true,
      'credito simples permite campos seguros e bloqueia roteamento de pagamento'
    );

    const prepararStale =
      prepararEdicaoTransacao_(
        {
          filtroId:
            txA.id,
          novoValor:
            61,
          novoDescricao: '',
          novaCategoria: '',
          novaConta: '',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        'QA stale',
        fakeContext,
        {
          origem:
            'QA'
        }
      );

    const atualStale =
      resolverTransacaoUnica_({
        id:
          txA.id
      });

    txSheet
      .getRange(
        atualStale
          .transacao
          ._linha,
        4
      )
      .setValue(
        'Alteracao concorrente QA'
      );

    SpreadsheetApp.flush();

    const staleResult =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA'
        }
      );

    const aposStale =
      resolverTransacaoUnica_({
        id:
          txA.id
      });

    assertF12_(
      'T24',
      prepararStale
        .precisaConfirmacao ===
        true &&
      staleResult.ok ===
        false &&
      aposStale
        .transacao
        .descricao ===
        'Alteracao concorrente QA' &&
      dinheiroParaCentavosV12_(
        aposStale
          .transacao
          .valor
      ) === 5490,
      'confirmacao obsoleta nao sobrescreve mudanca concorrente'
    );

    txSheet
      .getRange(
        aposStale
          .transacao
          ._linha,
        4
      )
      .setValue(
        'Mercado Edicao QA Corrigido'
      );

    SpreadsheetApp.flush();

    const auditId =
      confirmado
        .auditoriaId;

    const auditValues =
      auditSheet
        .getRange(
          2,
          1,
          Math.max(
            0,
            auditSheet
              .getLastRow() - 1
          ),
          14
        )
        .getValues();

    const auditRow =
      auditValues.find(
        row =>
          String(
            row[0] || ''
          ) ===
          String(
            auditId || ''
          )
      );

    let auditAntes = null;
    let auditDepois = null;

    if (auditRow) {
      try {
        auditAntes =
          JSON.parse(
            String(
              auditRow[5] ||
              '{}'
            )
          );

        auditDepois =
          JSON.parse(
            String(
              auditRow[6] ||
              '{}'
            )
          );
      } catch (e) {
        auditAntes = null;
        auditDepois = null;
      }
    }

    assertF12_(
      'T25',
      !!auditRow &&
      auditAntes &&
      auditDepois &&
      dinheiroParaCentavosV12_(
        auditAntes.valor
      ) === 4500 &&
      dinheiroParaCentavosV12_(
        auditDepois.valor
      ) === 5490 &&
      String(
        auditRow[8] || ''
      ) ===
        'QA' &&
      String(
        auditRow[9] || ''
      ) ===
        'QA-F12-REQ' &&
      String(
        auditRow[10] || ''
      ) ===
        'QA-F12-SESSION',
      'auditoria registra antes/depois e metadados'
    );

    const normalization =
      construirAtualizacoesEdicaoV12_(
        {
          novoDescricao: '',
          novaCategoria:
            ' ALIMENTAÇÃO ',
          novoValor: 0,
          novaConta:
            ' reserva qa ',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        resolverTransacaoUnica_({
          id:
            txB.id
        }).transacao,
        fakeContext
      );

    assertF12_(
      'T26',
      normalization.ok === true &&
      normalization
        .updates
        .categoria ===
        'Alimentacao' &&
      normalization
        .updates
        .conta ===
        'Conta Reserva QA',
      'categoria/conta sao resolvidas para valores cadastrados'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    const resultado = {
      ok:
        aprovados === 11,
      versao:
        FINANCE_AI.VERSION,
      aprovados:
        aprovados,
      total: 11,
      testes:
        testes
    };

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 1.2',
        aprovados +
          '/11 testes aprovados.' +
          (
            aprovados === 11
              ? '\n\nFase 1.2 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return resultado;
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 1.2',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      versao:
        FINANCE_AI.VERSION,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total: 11,
      testes:
        testes
    };
  } finally {
    limparEdicaoTransacaoPendente_();

    try {
      removerTransacoesQaV12_(
        fixtureIds
      );
    } catch (cleanupError) {
      console.error(
        'Falha ao limpar fixtures da Fase 1.2: ' +
        cleanupError
      );
    }

    try {
      removerAuditoriaQaV12_(
        auditIds
      );
    } catch (cleanupError) {
      console.error(
        'Falha ao limpar auditoria da Fase 1.2: ' +
        cleanupError
      );
    }

    if (pendingAnterior) {
      props.setProperty(
        pendingKey,
        pendingAnterior
      );
    } else {
      props.deleteProperty(
        pendingKey
      );
    }

    try {
      atualizarResumoFinanceiro_();
    } catch (e) {
      console.error(
        'Falha ao restaurar resumos apos QA Fase 1.2: ' +
        e
      );
    }
  }
}

function normalizarTexto_(texto) {
  return String(texto || '')
    .normalize('NFD')
    .replace(
      /[\u0300-\u036f]/g,
      ''
    )
    .trim()
    .toLowerCase();
}

function getApiKey_() {
  const key =
    PropertiesService
      .getScriptProperties()
      .getProperty(
        'GEMINI_API_KEY'
      );

  if (!key) {
    throw new Error(
      'GEMINI_API_KEY nao configurada. Abra Apps Script > Configuracoes do projeto > Propriedades do script.'
    );
  }

  return key;
}

function getOrCreateSheet_(ss, name) {
  return (
    ss.getSheetByName(name) ||
    ss.insertSheet(name)
  );
}

function formatHeader_(range) {
  range
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
}


function testarExclusaoTransacoesV12() {
  const ss =
    getFinanceSpreadsheet_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!txSheet) {
    throw new Error(
      'Aba Transacoes nao encontrada.'
    );
  }

  const auditSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.AUDIT
    );

  configurarAuditoria_(
    auditSheet
  );

  const fixtureIds = [];
  const auditIds = [];
  const testes = [];

  const props =
    PropertiesService
      .getUserProperties();

  const deleteKey =
    'FINANCE_AI_PENDING_TRANSACTION_DELETE';

  const editKey =
    'FINANCE_AI_PENDING_TRANSACTION_EDIT';

  const deleteAnterior =
    props.getProperty(
      deleteKey
    );

  const editAnterior =
    props.getProperty(
      editKey
    );

  function assertF13_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id: id,
      ok: ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    limparExclusaoTransacaoPendente_();
    limparEdicaoTransacaoPendente_();

    const txDelete =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F13-DEL-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        data:
          new Date(
            2026,
            8,
            11,
            14,
            0,
            0
          ),
        descricao:
          'Mercado Exclusao QA Unico',
        categoria:
          'Alimentacao',
        conta:
          'Conta Principal QA',
        valor:
          47.50,
        meioPagamento:
          'Pix'
      });

    const txCancel =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F13-CANCEL-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Cancelar Exclusao QA',
        valor:
          18
      });

    const txAmb1 =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F13-AMB1-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Ambiguo Exclusao QA',
        valor:
          30
      });

    const txAmb2 =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F13-AMB2-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Ambiguo Exclusao QA',
        valor:
          31
      });

    const txParcelada =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F13-PARC-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Parcelada Exclusao QA (1/3)',
        valor:
          100,
        meioPagamento:
          'Credito',
        cartao:
          'Cartao QA',
        parcelas:
          3,
        parcelaAtual:
          1,
        grupoParcelamento:
          'QA-F13-GRUPO-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        dataCompra:
          new Date(
            2026,
            8,
            1,
            12,
            0,
            0
          )
      });

    const txCredito =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F13-CRED-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Credito Simples Exclusao QA',
        valor:
          72,
        meioPagamento:
          'Credito',
        cartao:
          'Cartao QA',
        parcelas:
          1,
        parcelaAtual:
          1,
        grupoParcelamento: '',
        dataCompra:
          new Date(
            2026,
            8,
            2,
            12,
            0,
            0
          )
      });

    const txStale =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F13-STALE-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Stale Exclusao QA',
        valor:
          26
      });

    [
      txDelete,
      txCancel,
      txAmb1,
      txAmb2,
      txParcelada,
      txCredito,
      txStale
    ].forEach(tx => {
      fixtureIds.push(
        appendTransacaoQaV12_(
          txSheet,
          tx
        )
      );
    });

    SpreadsheetApp.flush();

    const preparar =
      prepararExclusaoTransacao_(
        {
          filtroId:
            txDelete.id
        },
        'QA excluir transacao',
        {
          origem:
            'QA',
          requestId:
            'QA-F13-REQ',
          sessionId:
            'QA-F13-SESSION'
        }
      );

    assertF13_(
      'T27',
      preparar
        .precisaConfirmacao ===
        true &&
      !!obterExclusaoTransacaoPendente_(),
      'exclusao unica prepara confirmacao'
    );

    const antesConfirmar =
      resolverTransacaoUnica_({
        id:
          txDelete.id
      });

    assertF13_(
      'T28',
      antesConfirmar.status ===
        'encontrada',
      'nenhuma exclusao ocorre antes da confirmacao'
    );

    const confirmado =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA'
        }
      );

    if (
      confirmado &&
      confirmado.auditoriaId
    ) {
      auditIds.push(
        confirmado.auditoriaId
      );
    }

    const depoisConfirmar =
      resolverTransacaoUnica_({
        id:
          txDelete.id
      });

    assertF13_(
      'T29',
      confirmado.ok ===
        true &&
      depoisConfirmar.status ===
        'nao_encontrada',
      'confirmacao exclui transacao'
    );

    const prepararCancelamento =
      prepararExclusaoTransacao_(
        {
          filtroId:
            txCancel.id
        },
        'QA cancelar exclusao',
        {
          origem:
            'QA'
        }
      );

    const cancelado =
      processarLancamento(
        'CANCELAR',
        {
          origem:
            'QA'
        }
      );

    const depoisCancelar =
      resolverTransacaoUnica_({
        id:
          txCancel.id
      });

    assertF13_(
      'T30',
      prepararCancelamento
        .precisaConfirmacao ===
        true &&
      cancelado.ok ===
        true &&
      depoisCancelar.status ===
        'encontrada',
      'cancelamento preserva transacao'
    );

    const ambiguo =
      prepararExclusaoTransacao_(
        {
          filtroDescricao:
            'Ambiguo Exclusao QA'
        },
        'QA exclusao ambigua',
        {
          origem:
            'QA'
        }
      );

    assertF13_(
      'T31',
      ambiguo
        .precisaRevisao ===
        true &&
      normalizarTexto_(
        ambiguo.mensagem
      ).includes(
        'nao vou escolher automaticamente'
      ),
      'multiplos candidatos nao sao escolhidos'
    );

    const inexistente =
      prepararExclusaoTransacao_(
        {
          filtroId:
            'QA-F13-INEXISTENTE-' +
            Utilities
              .getUuid()
        },
        'QA exclusao inexistente',
        {
          origem:
            'QA'
        }
      );

    assertF13_(
      'T32',
      inexistente
        .precisaRevisao ===
        true &&
      normalizarTexto_(
        inexistente.mensagem
      ).includes(
        'nao encontrei'
      ),
      'registro inexistente nao e excluido'
    );

    const parcelada =
      prepararExclusaoTransacao_(
        {
          filtroId:
            txParcelada.id
        },
        'QA excluir parcelada',
        {
          origem:
            'QA'
        }
      );

    assertF13_(
      'T33',
      parcelada
        .precisaRevisao ===
        true &&
      normalizarTexto_(
        parcelada.mensagem
      ).includes(
        'parceladas'
      ) &&
      resolverTransacaoUnica_({
        id:
          txParcelada.id
      }).status ===
        'encontrada',
      'parcelamento permanece protegido'
    );

    const creditoPreparado =
      prepararExclusaoTransacao_(
        {
          filtroId:
            txCredito.id
        },
        'QA excluir credito simples',
        {
          origem:
            'QA'
        }
      );

    const creditoConfirmado =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA'
        }
      );

    if (
      creditoConfirmado &&
      creditoConfirmado.auditoriaId
    ) {
      auditIds.push(
        creditoConfirmado.auditoriaId
      );
    }

    assertF13_(
      'T34',
      creditoPreparado
        .precisaConfirmacao ===
        true &&
      creditoConfirmado.ok ===
        true &&
      resolverTransacaoUnica_({
        id:
          txCredito.id
      }).status ===
        'nao_encontrada',
      'credito simples pode ser excluido com confirmacao'
    );

    const prepararStale =
      prepararExclusaoTransacao_(
        {
          filtroId:
            txStale.id
        },
        'QA stale exclusao',
        {
          origem:
            'QA'
        }
      );

    const atualStale =
      resolverTransacaoUnica_({
        id:
          txStale.id
      });

    txSheet
      .getRange(
        atualStale
          .transacao
          ._linha,
        4
      )
      .setValue(
        'Alteracao concorrente Exclusao QA'
      );

    SpreadsheetApp.flush();

    const staleResult =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA'
        }
      );

    const aposStale =
      resolverTransacaoUnica_({
        id:
          txStale.id
      });

    assertF13_(
      'T35',
      prepararStale
        .precisaConfirmacao ===
        true &&
      staleResult.ok ===
        false &&
      aposStale.status ===
        'encontrada' &&
      aposStale
        .transacao
        .descricao ===
        'Alteracao concorrente Exclusao QA',
      'confirmacao obsoleta nao exclui transacao alterada'
    );

    const auditId =
      confirmado
        .auditoriaId;

    const auditValues =
      auditSheet
        .getRange(
          2,
          1,
          Math.max(
            0,
            auditSheet
              .getLastRow() - 1
          ),
          14
        )
        .getValues();

    const auditRow =
      auditValues.find(
        row =>
          String(
            row[0] || ''
          ) ===
          String(
            auditId || ''
          )
      );

    let auditAntes = null;
    let auditDepois = 'INVALIDO';

    if (auditRow) {
      try {
        auditAntes =
          JSON.parse(
            String(
              auditRow[5] ||
              '{}'
            )
          );

        auditDepois =
          JSON.parse(
            String(
              auditRow[6] ||
              'null'
            )
          );
      } catch (e) {
        auditAntes = null;
        auditDepois =
          'INVALIDO';
      }
    }

    assertF13_(
      'T36',
      !!auditRow &&
      String(
        auditRow[2] || ''
      ) ===
        'ExcluirTransacao' &&
      auditAntes &&
      auditAntes.id ===
        txDelete.id &&
      auditDepois ===
        null &&
      String(
        auditRow[8] || ''
      ) ===
        'QA' &&
      String(
        auditRow[9] || ''
      ) ===
        'QA-F13-REQ' &&
      String(
        auditRow[10] || ''
      ) ===
        'QA-F13-SESSION',
      'auditoria registra exclusao com Antes e Depois=null'
    );

    const prepararEdicao =
      prepararEdicaoTransacao_(
        {
          filtroId:
            txCancel.id,
          novoValor:
            19,
          novoDescricao: '',
          novaCategoria: '',
          novaConta: '',
          novoMeioPagamento:
            'Nao informado',
          novaObservacao: ''
        },
        'QA pending edit',
        {
          categories: [
            'Alimentacao',
            'Outros'
          ],
          accountDetails: [
            {
              nome:
                'Conta QA',
              instituicao:
                'Banco QA',
              tipo:
                'Corrente'
            }
          ]
        },
        {
          origem:
            'QA'
        }
      );

    const prepararDeleteDepois =
      prepararExclusaoTransacao_(
        {
          filtroId:
            txCancel.id
        },
        'QA pending delete',
        {
          origem:
            'QA'
        }
      );

    assertF13_(
      'T37',
      prepararEdicao
        .precisaConfirmacao ===
        true &&
      prepararDeleteDepois
        .precisaConfirmacao ===
        true &&
      obterEdicaoTransacaoPendente_() ===
        null &&
      !!obterExclusaoTransacaoPendente_(),
      'somente uma mutacao sensivel permanece pendente'
    );

    limparExclusaoTransacaoPendente_();

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    const resultado = {
      ok:
        aprovados === 11,
      versao:
        FINANCE_AI.VERSION,
      aprovados:
        aprovados,
      total:
        11,
      testes:
        testes
    };

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 1.3',
        aprovados +
          '/11 testes aprovados.' +
          (
            aprovados === 11
              ? '\n\nFase 1.3 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return resultado;
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 1.3',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      versao:
        FINANCE_AI.VERSION,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        11,
      testes:
        testes
    };
  } finally {
    limparExclusaoTransacaoPendente_();
    limparEdicaoTransacaoPendente_();

    try {
      removerTransacoesQaV12_(
        fixtureIds
      );
    } catch (cleanupError) {
      console.error(
        'Falha ao limpar fixtures da Fase 1.3: ' +
        cleanupError
      );
    }

    try {
      removerAuditoriaQaV12_(
        auditIds
      );
    } catch (cleanupError) {
      console.error(
        'Falha ao limpar auditoria da Fase 1.3: ' +
        cleanupError
      );
    }

    if (
      deleteAnterior ===
        null
    ) {
      props.deleteProperty(
        deleteKey
      );
    } else {
      props.setProperty(
        deleteKey,
        deleteAnterior
      );
    }

    if (
      editAnterior ===
        null
    ) {
      props.deleteProperty(
        editKey
      );
    } else {
      props.setProperty(
        editKey,
        editAnterior
      );
    }
  }
}


function testarDesfazerOperacoesV12() {
  const ss =
    getFinanceSpreadsheet_();

  const txSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  if (!txSheet) {
    throw new Error(
      'Aba Transacoes nao encontrada.'
    );
  }

  const auditSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.AUDIT
    );

  configurarAuditoria_(
    auditSheet
  );

  const fixtureIds = [];
  const auditIds = [];
  const testes = [];

  const props =
    PropertiesService
      .getUserProperties();

  const undoKey =
    'FINANCE_AI_PENDING_UNDO';

  const undoAnterior =
    props.getProperty(
      undoKey
    );

  function assertF14_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id: id,
      ok: ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  function auditQa_(
    data
  ) {
    const created =
      registrarAuditoria_(
        Object.assign(
          {
            entidade:
              'Transacao',
            textoOriginal:
              'QA Finance AI Lite Fase 1.4',
            origem:
              'QA-F14',
            requestId:
              'QA-F14-REQ',
            sessionId:
              'QA-F14-SESSION'
          },
          data || {}
        )
      );

    auditIds.push(
      created.id
    );

    return created;
  }

  try {
    limparDesfazerOperacaoPendente_();
    limparEdicaoTransacaoPendente_();
    limparExclusaoTransacaoPendente_();

    // -----------------------------------------------------
    // T38-T43: undo de edicao
    // -----------------------------------------------------
    const txEditBefore =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F14-EDIT-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Undo Edit QA',
        valor:
          40,
        observacao:
          'antes'
      });

    const txEditAfter =
      Object.assign(
        {},
        txEditBefore,
        {
          valor:
            55,
          observacao:
            'depois'
        }
      );

    fixtureIds.push(
      appendTransacaoQaV12_(
        txSheet,
        txEditAfter
      )
    );

    const editAudit =
      auditQa_({
        operacao:
          'EditarTransacao',
        registroId:
          txEditBefore.id,
        antes:
          snapshotTransacaoV12_(
            txEditBefore
          ),
        depois:
          snapshotTransacaoV12_(
            txEditAfter
          )
      });

    const latest =
      obterUltimaAuditoriaReversivelV12_();

    assertF14_(
      'T38',
      !!latest &&
      latest.id ===
        editAudit.id &&
      latest.operacao ===
        'EditarTransacao',
      'ultima auditoria reversivel e identificada'
    );

    const prepararEdit =
      prepararDesfazerOperacao_(
        'Desfaca minha ultima alteracao',
        {
          origem:
            'QA-F14',
          requestId:
            'QA-F14-UNDO-1',
          sessionId:
            'QA-F14-SESSION'
        }
      );

    assertF14_(
      'T39',
      prepararEdit
        .precisaConfirmacao ===
        true &&
      !!obterDesfazerOperacaoPendente_(),
      'undo de edicao prepara confirmacao'
    );

    const antesConfirmar =
      resolverTransacaoUnica_({
        id:
          txEditBefore.id
      });

    assertF14_(
      'T40',
      antesConfirmar.status ===
        'encontrada' &&
      dinheiroParaCentavosV12_(
        antesConfirmar
          .transacao
          .valor
      ) === 5500,
      'nenhuma mudanca ocorre antes da confirmacao'
    );

    const confirmEdit =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA-F14'
        }
      );

    if (
      confirmEdit &&
      confirmEdit.auditoriaUndoId
    ) {
      auditIds.push(
        confirmEdit
          .auditoriaUndoId
      );
    }

    const afterUndoEdit =
      resolverTransacaoUnica_({
        id:
          txEditBefore.id
      });

    assertF14_(
      'T41',
      confirmEdit.ok ===
        true &&
      afterUndoEdit.status ===
        'encontrada' &&
      dinheiroParaCentavosV12_(
        afterUndoEdit
          .transacao
          .valor
      ) === 4000 &&
      afterUndoEdit
        .transacao
        .observacao ===
        'antes',
      'confirmacao restaura estado anterior da edicao'
    );

    const editAuditAfter =
      obterAuditoriaPorIdV12_(
        editAudit.id
      );

    assertF14_(
      'T42',
      !!editAuditAfter &&
      editAuditAfter.desfeito ===
        true &&
      editAuditAfter.desfeitoEm instanceof
        Date,
      'auditoria original e marcada como desfeita'
    );

    const undoAudit =
      obterAuditoriaPorIdV12_(
        confirmEdit
          .auditoriaUndoId
      );

    assertF14_(
      'T43',
      !!undoAudit &&
      undoAudit.operacao ===
        'DesfazerOperacao' &&
      undoAudit.registroId ===
        txEditBefore.id &&
      undoAudit.antes &&
      dinheiroParaCentavosV12_(
        undoAudit.antes.valor
      ) === 5500 &&
      undoAudit.depois &&
      dinheiroParaCentavosV12_(
        undoAudit.depois.valor
      ) === 4000,
      'desfazer gera evento proprio de auditoria'
    );

    // -----------------------------------------------------
    // T44: cancelar undo
    // -----------------------------------------------------
    const txCancelBefore =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F14-CANCEL-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Undo Cancel QA',
        valor:
          20
      });

    const txCancelAfter =
      Object.assign(
        {},
        txCancelBefore,
        {
          valor:
            23
        }
      );

    fixtureIds.push(
      appendTransacaoQaV12_(
        txSheet,
        txCancelAfter
      )
    );

    const cancelAudit =
      auditQa_({
        operacao:
          'EditarTransacao',
        registroId:
          txCancelBefore.id,
        antes:
          snapshotTransacaoV12_(
            txCancelBefore
          ),
        depois:
          snapshotTransacaoV12_(
            txCancelAfter
          )
      });

    const prepCancel =
      prepararDesfazerOperacao_(
        'Desfazer',
        {
          origem:
            'QA-F14'
        }
      );

    const cancelResult =
      processarLancamento(
        'CANCELAR',
        {
          origem:
            'QA-F14'
        }
      );

    const cancelTx =
      resolverTransacaoUnica_({
        id:
          txCancelBefore.id
      });

    const cancelAuditAfter =
      obterAuditoriaPorIdV12_(
        cancelAudit.id
      );

    assertF14_(
      'T44',
      prepCancel
        .precisaConfirmacao ===
        true &&
      cancelResult.ok ===
        true &&
      cancelTx.status ===
        'encontrada' &&
      dinheiroParaCentavosV12_(
        cancelTx
          .transacao
          .valor
      ) === 2300 &&
      cancelAuditAfter.desfeito ===
        false,
      'cancelamento preserva operacao original'
    );

    // -----------------------------------------------------
    // T45-T46: undo de exclusao
    // -----------------------------------------------------
    const txDeleted =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F14-DEL-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Undo Delete QA',
        categoria:
          'Alimentacao',
        valor:
          66.7,
        conta:
          'Conta QA',
        observacao:
          'restaurar'
      });

    fixtureIds.push(
      txDeleted.id
    );

    const deleteAudit =
      auditQa_({
        operacao:
          'ExcluirTransacao',
        registroId:
          txDeleted.id,
        antes:
          snapshotTransacaoV12_(
            txDeleted
          ),
        depois:
          null
      });

    const prepDelete =
      prepararDesfazerOperacao_(
        'Desfaca a ultima exclusao',
        {
          origem:
            'QA-F14'
        }
      );

    const confirmDelete =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA-F14'
        }
      );

    if (
      confirmDelete &&
      confirmDelete.auditoriaUndoId
    ) {
      auditIds.push(
        confirmDelete
          .auditoriaUndoId
      );
    }

    const restoredDelete =
      resolverTransacaoUnica_({
        id:
          txDeleted.id
      });

    assertF14_(
      'T45',
      prepDelete
        .precisaConfirmacao ===
        true &&
      confirmDelete.ok ===
        true &&
      restoredDelete.status ===
        'encontrada',
      'undo de exclusao restaura a transacao'
    );

    assertF14_(
      'T46',
      restoredDelete
        .transacao
        .descricao ===
        txDeleted.descricao &&
      dinheiroParaCentavosV12_(
        restoredDelete
          .transacao
          .valor
      ) === 6670 &&
      restoredDelete
        .transacao
        .observacao ===
        'restaurar',
      'restauracao preserva ID e campos principais'
    );

    // -----------------------------------------------------
    // T47: stale edit blocks undo
    // -----------------------------------------------------
    const txStaleBefore =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F14-STALE-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Undo Stale QA',
        valor:
          30
      });

    const txStaleAfter =
      Object.assign(
        {},
        txStaleBefore,
        {
          valor:
            35
        }
      );

    fixtureIds.push(
      appendTransacaoQaV12_(
        txSheet,
        txStaleAfter
      )
    );

    const staleAudit =
      auditQa_({
        operacao:
          'EditarTransacao',
        registroId:
          txStaleBefore.id,
        antes:
          snapshotTransacaoV12_(
            txStaleBefore
          ),
        depois:
          snapshotTransacaoV12_(
            txStaleAfter
          )
      });

    const prepStale =
      prepararDesfazerOperacao_(
        'Desfazer ultima alteracao',
        {
          origem:
            'QA-F14'
        }
      );

    const staleTx =
      resolverTransacaoUnica_({
        id:
          txStaleBefore.id
      });

    txSheet
      .getRange(
        staleTx
          .transacao
          ._linha,
        6
      )
      .setValue(
        37
      );

    SpreadsheetApp.flush();

    const staleConfirm =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA-F14'
        }
      );

    const staleAfter =
      resolverTransacaoUnica_({
        id:
          txStaleBefore.id
      });

    const staleAuditAfter =
      obterAuditoriaPorIdV12_(
        staleAudit.id
      );

    assertF14_(
      'T47',
      prepStale
        .precisaConfirmacao ===
        true &&
      staleConfirm.ok ===
        false &&
      dinheiroParaCentavosV12_(
        staleAfter
          .transacao
          .valor
      ) === 3700 &&
      staleAuditAfter.desfeito ===
        false,
      'transacao alterada depois do pedido bloqueia undo'
    );

    // Mark stale audit as undone manually for isolation.
    marcarAuditoriaDesfeitaV12_(
      staleAudit.id,
      true,
      new Date()
    );

    // -----------------------------------------------------
    // T48: conflict on restoring deleted ID
    // -----------------------------------------------------
    const txConflict =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F14-CONFLICT-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Undo Conflict QA',
        valor:
          41
      });

    const conflictAudit =
      auditQa_({
        operacao:
          'ExcluirTransacao',
        registroId:
          txConflict.id,
        antes:
          snapshotTransacaoV12_(
            txConflict
          ),
        depois:
          null
      });

    fixtureIds.push(
      appendTransacaoQaV12_(
        txSheet,
        Object.assign(
          {},
          txConflict,
          {
            descricao:
              'Mesmo ID recriado QA'
          }
        )
      )
    );

    const conflictPrep =
      prepararDesfazerOperacao_(
        'Desfazer',
        {
          origem:
            'QA-F14'
        }
      );

    const conflictAuditAfter =
      obterAuditoriaPorIdV12_(
        conflictAudit.id
      );

    assertF14_(
      'T48',
      conflictPrep.ok ===
        false &&
      conflictPrep
        .precisaRevisao ===
        true &&
      conflictAuditAfter.desfeito ===
        false,
      'ID ja existente bloqueia restauracao da exclusao'
    );

    marcarAuditoriaDesfeitaV12_(
      conflictAudit.id,
      true,
      new Date()
    );

    // -----------------------------------------------------
    // T49: new reversible operation invalidates pending undo
    // -----------------------------------------------------
    const txOldBefore =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F14-OLD-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Undo Old QA',
        valor:
          10
      });

    const txOldAfter =
      Object.assign(
        {},
        txOldBefore,
        {
          valor:
            11
        }
      );

    fixtureIds.push(
      appendTransacaoQaV12_(
        txSheet,
        txOldAfter
      )
    );

    const oldAudit =
      auditQa_({
        operacao:
          'EditarTransacao',
        registroId:
          txOldBefore.id,
        antes:
          snapshotTransacaoV12_(
            txOldBefore
          ),
        depois:
          snapshotTransacaoV12_(
            txOldAfter
          )
      });

    const prepOld =
      prepararDesfazerOperacao_(
        'Desfazer',
        {
          origem:
            'QA-F14'
        }
      );

    const txNewBefore =
      criarTransacaoQaV12_({
        id:
          'QA-V12-F14-NEW-' +
          Utilities
            .getUuid()
            .slice(
              0,
              6
            ),
        descricao:
          'Undo New QA',
        valor:
          12
      });

    const txNewAfter =
      Object.assign(
        {},
        txNewBefore,
        {
          valor:
            13
        }
      );

    fixtureIds.push(
      appendTransacaoQaV12_(
        txSheet,
        txNewAfter
      )
    );

    const newAudit =
      auditQa_({
        operacao:
          'EditarTransacao',
        registroId:
          txNewBefore.id,
        antes:
          snapshotTransacaoV12_(
            txNewBefore
          ),
        depois:
          snapshotTransacaoV12_(
            txNewAfter
          )
      });

    const oldConfirm =
      processarLancamento(
        'CONFIRMAR',
        {
          origem:
            'QA-F14'
        }
      );

    assertF14_(
      'T49',
      prepOld
        .precisaConfirmacao ===
        true &&
      oldConfirm.ok ===
        false &&
      normalizarTexto_(
        oldConfirm.mensagem
      ).includes(
        'operacao reversivel mais recente'
      ) &&
      obterAuditoriaPorIdV12_(
        oldAudit.id
      ).desfeito ===
        false &&
      obterAuditoriaPorIdV12_(
        newAudit.id
      ).desfeito ===
        false,
      'nova operacao reversivel invalida confirmacao antiga'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    const resultado = {
      ok:
        aprovados === 12,
      versao:
        FINANCE_AI.VERSION,
      aprovados:
        aprovados,
      total:
        12,
      testes:
        testes
    };

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 1.4',
        aprovados +
          '/12 testes aprovados.' +
          (
            aprovados === 12
              ? '\n\nFase 1.4 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return resultado;
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 1.4',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      versao:
        FINANCE_AI.VERSION,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        12,
      testes:
        testes
    };
  } finally {
    limparDesfazerOperacaoPendente_();

    try {
      removerTransacoesQaV12_(
        fixtureIds
      );
    } catch (cleanupError) {
      console.error(
        'Falha ao limpar fixtures da Fase 1.4: ' +
        cleanupError
      );
    }

    try {
      removerAuditoriaQaV12_(
        auditIds
      );
    } catch (cleanupError) {
      console.error(
        'Falha ao limpar Auditoria da Fase 1.4: ' +
        cleanupError
      );
    }

    if (
      undoAnterior ===
        null
    ) {
      props.deleteProperty(
        undoKey
      );
    } else {
      props.setProperty(
        undoKey,
        undoAnterior
      );
    }
  }
}


function testarDashboardV2() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.DASHBOARD
    );

  const testes = [];

  function assertD2_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id:
        id,
      ok:
        ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    const result =
      atualizarDashboardV2_();

    assertD2_(
      'T50',
      result.ok === true &&
      normalizarTexto_(
        sheet
          .getRange('A1')
          .getDisplayValue()
      ).includes(
        'dashboard v2'
      ),
      'Dashboard v2 configurado'
    );

    const mes =
      sheet
        .getRange('B3')
        .getValue();

    assertD2_(
      'T51',
      mes instanceof Date &&
      !isNaN(
        mes.getTime()
      ),
      'mes de referencia e uma data valida'
    );

    const labels =
      [
        'A5',
        'C5',
        'E5',
        'G5',
        'I5',
        'K5'
      ]
        .map(a1 =>
          String(
            sheet
              .getRange(a1)
              .getDisplayValue()
          )
        );

    assertD2_(
      'T52',
      labels.join('|') ===
        [
          'Receitas',
          'Despesas',
          'Resultado',
          'Taxa de poupanca',
          'Saldo total',
          'Proxima fatura'
        ].join('|'),
      'seis KPIs principais presentes'
    );

    const cards =
      [
        'A6',
        'C6',
        'E6',
        'G6',
        'I6',
        'K6'
      ]
        .map(a1 =>
          sheet
            .getRange(a1)
            .getValue()
        );

    assertD2_(
      'T53',
      cards.every(value =>
        typeof value ===
          'number'
      ),
      'KPIs possuem valores numericos'
    );

    const errorCells =
      sheet
        .getRange(
          'A1:L39'
        )
        .getDisplayValues()
        .flat()
        .filter(value =>
          String(
            value || ''
          ).includes(
            '#ERROR!'
          )
        );

    assertD2_(
      'T54',
      errorCells.length === 0,
      'Dashboard nao possui #ERROR!'
    );

    assertD2_(
      'T55',
      sheet
        .getRange('A10')
        .getDisplayValue() ===
        'Despesas por categoria',
      'secao de categorias presente'
    );

    assertD2_(
      'T56',
      sheet
        .getRange('E10')
        .getDisplayValue() ===
        'Orcamentos prioritarios',
      'secao de orcamentos presente'
    );

    assertD2_(
      'T57',
      sheet
        .getRange('I10')
        .getDisplayValue() ===
        'Metas financeiras',
      'secao de metas presente'
    );

    assertD2_(
      'T58',
      sheet
        .getRange('E19')
        .getDisplayValue() ===
        'Forecast',
      'secao de forecast presente'
    );

    const helperHeaders =
      sheet
        .getRange(
          'N1:Q1'
        )
        .getDisplayValues()[0];

    assertD2_(
      'T59',
      helperHeaders.join('|') ===
        'Competencia|Receitas|Despesas|Resultado',
      'historico de 6 meses preparado para graficos'
    );

    assertD2_(
      'T60',
      sheet
        .getCharts()
        .length >=
        3,
      'ao menos tres graficos foram criados'
    );

    const mesAntes =
      sheet
        .getRange('B3')
        .getValue();

    atualizarDashboardV2_();

    const mesDepois =
      sheet
        .getRange('B3')
        .getValue();

    assertD2_(
      'T61',
      mesAntes instanceof Date &&
      mesDepois instanceof Date &&
      Utilities.formatDate(
        mesAntes,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      ) ===
      Utilities.formatDate(
        mesDepois,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      ),
      'atualizacao preserva mes selecionado'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 2.1',
        aprovados +
          '/12 testes aprovados.' +
          (
            aprovados === 12
              ? '\n\nFase 2.1 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 12,
      aprovados:
        aprovados,
      total:
        12,
      testes:
        testes
    };
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 2.1',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        12,
      testes:
        testes
    };
  }
}


function testarDashboardTendenciasV22() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.DASHBOARD
    );

  const testes = [];

  function assertD22_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id:
        id,
      ok:
        ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    const mesAntes =
      mesReferenciaDashboardV2_(
        sheet
      );

    const resultado =
      atualizarDashboardV2_();

    const comparativo =
      comparativoDashboardV22_(
        mesAntes
      );

    const receitaUp =
      variacaoDashboardV22_(
        120,
        100,
        'alta'
      );

    assertD22_(
      'T62',
      receitaUp.direcao ===
        'alta' &&
      receitaUp.favoravel ===
        true &&
      receitaUp.texto.includes(
        '20.0%'
      ),
      'alta de receita e classificada como favoravel'
    );

    const despesaUp =
      variacaoDashboardV22_(
        120,
        100,
        'baixa'
      );

    assertD22_(
      'T63',
      despesaUp.direcao ===
        'alta' &&
      despesaUp.favoravel ===
        false,
      'alta de despesa e classificada como desfavoravel'
    );

    const taxa =
      variacaoPontosPercentuaisDashboardV22_(
        0.25,
        0.20
      );

    assertD22_(
      'T64',
      taxa.direcao ===
        'alta' &&
      taxa.favoravel ===
        true &&
      taxa.texto.includes(
        '5.0 p.p.'
      ),
      'taxa de poupanca usa pontos percentuais'
    );

    assertD22_(
      'T65',
      comparativo
        .mesAnterior
        .getMonth() ===
        (
          comparativo
            .mesAtual
            .getMonth() +
          11
        ) % 12,
      'mes anterior e calculado corretamente'
    );

    assertD22_(
      'T66',
      sheet
        .getRange(
          'A19'
        )
        .getDisplayValue() ===
        'Comparativo mensal' &&
      sheet
        .getRange(
          'D19'
        )
        .getDisplayValue() ===
        'Variacao',
      'tabela comparativa mensal presente'
    );

    const badges =
      [
        'A8',
        'C8',
        'E8',
        'G8',
        'I8',
        'K8'
      ]
        .map(a1 =>
          String(
            sheet
              .getRange(a1)
              .getDisplayValue() || ''
          ).trim()
        );

    assertD22_(
      'T67',
      badges.every(
        value =>
          value.length > 0
      ),
      'seis indicadores visuais dos KPIs presentes'
    );

    assertD22_(
      'T68',
      sheet
        .getRange(
          'J19'
        )
        .getDisplayValue() ===
        'Indicadores do mes' &&
      sheet
        .getRange(
          'J24'
        )
        .getDisplayValue() ===
        'Status financeiro',
      'painel de indicadores avancados presente'
    );

    assertD22_(
      'T69',
      Number.isFinite(
        comparativo
          .ritmoDiario
      ) &&
      comparativo
        .ritmoDiario >= 0,
      'ritmo diario e numerico'
    );

    assertD22_(
      'T70',
      Number.isFinite(
        comparativo
          .projecaoDespesas
      ) &&
      comparativo
        .projecaoDespesas >= 0,
      'projecao de despesas e numerica'
    );

    assertD22_(
      'T71',
      [
        'Saudavel',
        'Estavel',
        'Atencao',
        'Pressao'
      ].includes(
        comparativo
          .statusFinanceiro
      ),
      'status financeiro possui classificacao valida'
    );

    assertD22_(
      'T72',
      Array.isArray(
        comparativo
          .orcamentos
      ),
      'orcamentos do mes selecionado sao calculados deterministicamente'
    );

    assertD22_(
      'T73',
      quantidadeGraficosDashboardV2_(
        sheet
      ) ===
        4,
      'quatro graficos do Dashboard v2 presentes'
    );

    const errorCells =
      sheet
        .getRange(
          'A1:L24'
        )
        .getDisplayValues()
        .flat()
        .filter(value =>
          String(
            value || ''
          ).includes(
            '#ERROR!'
          )
        );

    assertD22_(
      'T74',
      errorCells.length ===
        0,
      'Dashboard 2.2 nao possui #ERROR!'
    );

    const mesDepois =
      mesReferenciaDashboardV2_(
        sheet
      );

    assertD22_(
      'T75',
      resultado.ok ===
        true &&
      Utilities.formatDate(
        mesAntes,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      ) ===
      Utilities.formatDate(
        mesDepois,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      ) &&
      historicoMensalDashboardV2_(
        mesDepois,
        6
      ).length ===
        6,
      'mes selecionado e historico de 6 meses permanecem preservados'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 2.2',
        aprovados +
          '/14 testes aprovados.' +
          (
            aprovados === 14
              ? '\n\nFase 2.2 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 14,
      aprovados:
        aprovados,
      total:
        14,
      testes:
        testes
    };
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 2.2',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        14,
      testes:
        testes
    };
  }
}


function testarDashboardFiltrosV23() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.DASHBOARD
    );

  const testes = [];

  const mesOriginal =
    mesReferenciaDashboardV2_(
      sheet
    );

  const filtrosOriginais =
    lerFiltrosDashboardV23_(
      sheet
    );

  function assertD23_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id:
        id,
      ok:
        ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    atualizarDashboardV2_();

    const validationConta =
      sheet
        .getRange(
          'D3'
        )
        .getDataValidation();

    const validationCartao =
      sheet
        .getRange(
          'F3'
        )
        .getDataValidation();

    const validationCategoria =
      sheet
        .getRange(
          'H3'
        )
        .getDataValidation();

    assertD23_(
      'T76',
      !!validationConta &&
      !!validationCartao &&
      !!validationCategoria,
      'tres seletores possuem validacao de dados'
    );

    const synthetic = [
      {
        id:
          'A',
        conta:
          'Santander',
        cartao:
          'Visa',
        categoria:
          'Alimentacao'
      },
      {
        id:
          'B',
        conta:
          'Santander',
        cartao:
          'Master',
        categoria:
          'Transporte'
      },
      {
        id:
          'C',
        conta:
          'Nubank',
        cartao:
          'Visa',
        categoria:
          'Alimentacao'
      }
    ];

    const filteredSynthetic =
      aplicarFiltrosTransacoesDashboardV23_(
        synthetic,
        {
          conta:
            ' santander ',
          cartao:
            'VISA',
          categoria:
            'alimentação'
        }
      );

    assertD23_(
      'T77',
      filteredSynthetic.length ===
        1 &&
      filteredSynthetic[0].id ===
        'A',
      'filtros combinados usam AND e normalizacao'
    );

    const todosSynthetic =
      aplicarFiltrosTransacoesDashboardV23_(
        synthetic,
        {
          conta:
            'Todos',
          cartao:
            'Todos',
          categoria:
            'Todas'
        }
      );

    assertD23_(
      'T78',
      todosSynthetic.length ===
        3,
      'Todos/Todas nao restringem resultados'
    );

    const opcoes =
      opcoesFiltrosDashboardV23_();

    assertD23_(
      'T79',
      opcoes.contas[0] ===
        'Todos' &&
      opcoes.cartoes[0] ===
        'Todos' &&
      opcoes.categorias[0] ===
        'Todas',
      'listas de filtro possuem opcoes globais'
    );

    const navRanges = [
      'A4:B4',
      'C4:D4',
      'E4:F4',
      'G4:H4',
      'I4:J4',
      'K4:L4'
    ];

    const navLinks =
      navRanges.map(
        rangeA1 => {
          const rich =
            sheet
              .getRange(
                rangeA1
              )
              .getCell(
                1,
                1
              )
              .getRichTextValue();

          return rich &&
            rich.getLinkUrl();
        }
      );

    assertD23_(
      'T80',
      navLinks.filter(
        Boolean
      ).length >= 5,
      'navegacao interna possui links para as abas principais'
    );

    assertD23_(
      'T81',
      sheet
        .getRange(
          'A25'
        )
        .getDisplayValue()
        .startsWith(
          'Detalhamento'
        ) &&
      sheet
        .getRange(
          'A26'
        )
        .getDisplayValue() ===
        'Data' &&
      sheet
        .getRange(
          'H26'
        )
        .getDisplayValue() ===
        'Valor',
      'secao de detalhamento presente'
    );

    const metricas =
      metricasDashboardV2_(
        mesOriginal,
        filtrosOriginais
      );

    const detalheTitulo =
      sheet
        .getRange(
          'A25'
        )
        .getDisplayValue();

    assertD23_(
      'T82',
      detalheTitulo.includes(
        String(
          metricas
            .transacoes
            .length
        ) +
        ' lancamento'
      ),
      'contador de detalhamento corresponde aos filtros'
    );

    const historico =
      historicoMensalDashboardV2_(
        mesOriginal,
        6,
        filtrosOriginais
      );

    assertD23_(
      'T83',
      historico.length ===
        6,
      'historico filtravel preserva seis competencias'
    );

    const comparativo =
      comparativoDashboardV22_(
        mesOriginal,
        filtrosOriginais
      );

    assertD23_(
      'T84',
      !!comparativo &&
      !!comparativo.atual &&
      !!comparativo.anterior,
      'comparativo mensal aceita os mesmos filtros'
    );

    const b3Antes =
      sheet
        .getRange(
          'B3'
        )
        .getValue();

    mudarMesDashboardV23_(
      -1
    );

    const b3Anterior =
      sheet
        .getRange(
          'B3'
        )
        .getValue();

    assertD23_(
      'T85',
      b3Antes instanceof Date &&
      b3Anterior instanceof Date &&
      (
        b3Antes.getFullYear() *
          12 +
        b3Antes.getMonth()
      ) -
      (
        b3Anterior.getFullYear() *
          12 +
        b3Anterior.getMonth()
      ) ===
        1,
      'navegacao para mes anterior funciona'
    );

    mudarMesDashboardV23_(
      1
    );

    const b3Restaurado =
      sheet
        .getRange(
          'B3'
        )
        .getValue();

    assertD23_(
      'T86',
      Utilities.formatDate(
        b3Antes,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      ) ===
      Utilities.formatDate(
        b3Restaurado,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      ),
      'navegacao para proximo mes restaura competencia'
    );

    sheet
      .getRange(
        'D3'
      )
      .setValue(
        opcoes.contas.length > 1
          ? opcoes.contas[1]
          : 'Todos'
      );

    sheet
      .getRange(
        'F3'
      )
      .setValue(
        opcoes.cartoes.length > 1
          ? opcoes.cartoes[1]
          : 'Todos'
      );

    sheet
      .getRange(
        'H3'
      )
      .setValue(
        opcoes.categorias.length > 1
          ? opcoes.categorias[1]
          : 'Todas'
      );

    atualizarDashboardV2_();

    const filtrosDepoisUpdate =
      lerFiltrosDashboardV23_(
        sheet
      );

    assertD23_(
      'T87',
      (
        opcoes.contas.length <= 1 ||
        !!filtrosDepoisUpdate.conta
      ) &&
      (
        opcoes.cartoes.length <= 1 ||
        !!filtrosDepoisUpdate.cartao
      ) &&
      (
        opcoes.categorias.length <= 1 ||
        !!filtrosDepoisUpdate.categoria
      ),
      'filtros selecionados sobrevivem a atualizacao'
    );

    limparFiltrosDashboardV23_(
      sheet
    );

    atualizarDashboardV2_();

    const filtrosLimpos =
      lerFiltrosDashboardV23_(
        sheet
      );

    assertD23_(
      'T88',
      !filtrosLimpos.conta &&
      !filtrosLimpos.cartao &&
      !filtrosLimpos.categoria,
      'limpar filtros restaura visao global'
    );

    assertD23_(
      'T89',
      quantidadeGraficosDashboardV2_(
        sheet
      ) ===
        4,
      'quatro graficos continuam disponiveis'
    );

    const errors =
      sheet
        .getRange(
          'A1:L39'
        )
        .getDisplayValues()
        .flat()
        .filter(
          value =>
            String(
              value || ''
            ).includes(
              '#ERROR!'
            )
        );

    assertD23_(
      'T90',
      errors.length ===
        0,
      'filtros e detalhamento nao geram #ERROR!'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 2.3',
        aprovados +
          '/15 testes aprovados.' +
          (
            aprovados === 15
              ? '\n\nFase 2.3 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 15,
      aprovados:
        aprovados,
      total:
        15,
      testes:
        testes
    };
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 2.3',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        15,
      testes:
        testes
    };
  } finally {
    try {
      sheet
        .getRange(
          'B3'
        )
        .setValue(
          mesOriginal
        );

      const opcoes =
        opcoesFiltrosDashboardV23_();

      sheet
        .getRange(
          'D3'
        )
        .setValue(
          selecionarOpcaoValidaDashboardV23_(
            filtrosOriginais.conta,
            opcoes.contas,
            'Todos'
          )
        );

      sheet
        .getRange(
          'F3'
        )
        .setValue(
          selecionarOpcaoValidaDashboardV23_(
            filtrosOriginais.cartao,
            opcoes.cartoes,
            'Todos'
          )
        );

      sheet
        .getRange(
          'H3'
        )
        .setValue(
          selecionarOpcaoValidaDashboardV23_(
            filtrosOriginais.categoria,
            opcoes.categorias,
            'Todas'
          )
        );

      atualizarDashboardV2_();
    } catch (cleanupError) {
      console.error(
        'Falha ao restaurar estado do Dashboard apos teste 2.3: ' +
        cleanupError
      );
    }
  }
}


function testarDashboardUxV24() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.DASHBOARD
    );

  const testes = [];

  function assertD24_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id:
        id,
      ok:
        ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    const result =
      atualizarDashboardV2_();

    assertD24_(
      'T91',
      result.ok ===
        true &&
      sheet
        .getRange(
          'A1'
        )
        .getBackground()
        .toUpperCase() ===
        '#0F172A',
      'cabecalho principal possui hierarquia visual'
    );

    assertD24_(
      'T92',
      sheet
        .getRowHeight(
          1
        ) ===
        38 &&
      sheet
        .getRowHeight(
          3
        ) ===
        34 &&
      sheet
        .getRowHeight(
          25
        ) ===
        30,
      'alturas principais foram ajustadas'
    );

    assertD24_(
      'T93',
      sheet
        .getColumnWidth(
          1
        ) ===
        145 &&
      sheet
        .getColumnWidth(
          5
        ) ===
        155 &&
      sheet
        .getColumnWidth(
          12
        ) ===
        115,
      'larguras principais foram refinadas'
    );

    assertD24_(
      'T94',
      sheet
        .getRange(
          'B3'
        )
        .getNote()
        .length > 0 &&
      sheet
        .getRange(
          'D3'
        )
        .getNote()
        .length > 0 &&
      sheet
        .getRange(
          'F3'
        )
        .getNote()
        .length > 0 &&
      sheet
        .getRange(
          'H3'
        )
        .getNote()
        .length > 0,
      'filtros possuem ajuda contextual'
    );

    assertD24_(
      'T95',
      sheet
        .getRange(
          'A5'
        )
        .getBackground() !==
      sheet
        .getRange(
          'C5'
        )
        .getBackground(),
      'cards de Receita e Despesa possuem diferenciacao semantica'
    );

    assertD24_(
      'T96',
      sheet
        .getRange(
          'E6'
        )
        .getBackground()
        .length > 0 &&
      sheet
        .getRange(
          'G6'
        )
        .getBackground()
        .length > 0,
      'cards Resultado e Taxa possuem acabamento visual'
    );

    const statusBand =
      sheet
        .getRange(
          'A9'
        )
        .getDisplayValue();

    assertD24_(
      'T97',
      statusBand.includes(
        'Status do mes:'
      ) &&
      statusBand.includes(
        'Atualizado em'
      ),
      'faixa de status do mes presente'
    );

    assertD24_(
      'T98',
      sheet
        .getRange(
          'A46'
        )
        .getDisplayValue() ===
        'Graficos e tendencias',
      'secao de graficos possui titulo visual'
    );

    assertD24_(
      'T99',
      sheet
        .getRange(
          'A11'
        )
        .getBackground() !==
      sheet
        .getRange(
          'A12'
        )
        .getBackground(),
      'tabela de categorias possui zebra striping'
    );

    assertD24_(
      'T100',
      sheet
        .getRange(
          'A27'
        )
        .getBackground() !==
      sheet
        .getRange(
          'A28'
        )
        .getBackground(),
      'drill-down possui zebra striping'
    );

    assertD24_(
      'T101',
      sheet
        .getFrozenRows() ===
        4,
      'cabecalho e navegacao permanecem congelados'
    );

    assertD24_(
      'T102',
      sheet
        .getRange(
          'K3'
        )
        .getDisplayValue()
        .includes(
          'Fase 2.4'
        ),
      'identificacao da fase visual presente'
    );

    assertD24_(
      'T103',
      quantidadeGraficosDashboardV2_(
        sheet
      ) ===
        4,
      'quatro graficos continuam preservados'
    );

    const errors =
      sheet
        .getRange(
          'A1:L46'
        )
        .getDisplayValues()
        .flat()
        .filter(
          value =>
            String(
              value || ''
            ).includes(
              '#ERROR!'
            )
        );

    assertD24_(
      'T104',
      errors.length ===
        0,
      'acabamento visual nao introduziu #ERROR!'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 2.4',
        aprovados +
          '/14 testes aprovados.' +
          (
            aprovados === 14
              ? '\n\nFase 2.4 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 14,
      aprovados:
        aprovados,
      total:
        14,
      testes:
        testes
    };
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 2.4',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        14,
      testes:
        testes
    };
  }
}


function testarMotorInsightsV31() {
  const testes = [];

  function assertI31_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id:
        id,
      ok:
        ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    const contextoSintetico = {
      metricas: {
        receitas:
          3000,
        despesas:
          3300,
        resultado:
          -300,
        taxaPoupanca:
          -0.10,
        categorias: [
          {
            categoria:
              'Alimentacao',
            valor:
              1600
          },
          {
            categoria:
              'Transporte',
            valor:
              800
          }
        ]
      },
      padroes: {
        gastoAtual:
          2200,
        gastoAnteriorComparavel:
          1500,
        variacaoTotal:
          0.4666666667,
        alertasOrcamento: [
          {
            categoria:
              'Alimentacao',
            limite:
              1000,
            gasto:
              1200,
            uso:
              1.2,
            ritmoEsperado:
              0.5,
            status:
              'Acima do limite'
          },
          {
            categoria:
              'Transporte',
            limite:
              1000,
            gasto:
              920,
            uso:
              0.92,
            ritmoEsperado:
              0.5,
            status:
              'Proximo do limite'
          }
        ],
        anomalias: [
          {
            data:
              new Date(),
            descricao:
              'Compra QA',
            categoria:
              'Compras',
            valor:
              300,
            referencia:
              80,
            criterio:
              'Mesma descricao'
          }
        ],
        mudancasCategorias: [
          {
            categoria:
              'Lazer',
            atual:
              400,
            anterior:
              150,
            diferenca:
              250,
            variacao:
              1.6667,
            sinal:
              'Aumento'
          }
        ],
        tendenciaFatura:
          'Crescimento por 3 meses'
      },
      comparativo: {
        maiorCategoria: {
          categoria:
            'Alimentacao',
          valor:
            1600
        },
        participacaoMaiorCategoria:
          1600 / 3300
      }
    };

    const insights =
      gerarInsightsDeterministicosV31_(
        contextoSintetico
      );

    assertI31_(
      'T105',
      insights.length >=
        7,
      'contexto sintetico gera varios insights'
    );

    assertI31_(
      'T106',
      insights.some(
        item =>
          item.tipo ===
            'Resultado' &&
          item.prioridade ===
            'Alta'
      ),
      'resultado negativo gera prioridade alta'
    );

    assertI31_(
      'T107',
      insights.some(
        item =>
          item.tipo ===
            'Orcamento' &&
          item.referencia ===
            'alimentacao' &&
          item.prioridade ===
            'Alta'
      ),
      'orcamento excedido gera prioridade alta'
    );

    assertI31_(
      'T108',
      insights.some(
        item =>
          item.tipo ===
            'Orcamento' &&
          item.referencia ===
            'transporte' &&
          item.prioridade ===
            'Media'
      ),
      'orcamento proximo do limite gera prioridade media'
    );

    assertI31_(
      'T109',
      insights.some(
        item =>
          item.tipo ===
            'Anomalia' &&
          item.titulo.includes(
            'Compra QA'
          )
      ),
      'anomalia gera insight explicito'
    );

    assertI31_(
      'T110',
      insights.some(
        item =>
          item.tipo ===
            'Ritmo' &&
          item.prioridade ===
            'Alta'
      ),
      'aumento forte do ritmo gera prioridade alta'
    );

    assertI31_(
      'T111',
      insights.some(
        item =>
          item.tipo ===
            'Categoria' &&
          item.referencia ===
            'lazer'
      ),
      'aumento de categoria gera insight'
    );

    assertI31_(
      'T112',
      insights.some(
        item =>
          item.tipo ===
            'Cartao' &&
          item.prioridade ===
            'Alta'
      ),
      'crescimento de fatura por tres meses gera alerta alto'
    );

    const ids =
      insights.map(
        item =>
          item.id
      );

    assertI31_(
      'T113',
      new Set(
        ids
      ).size ===
        ids.length,
      'IDs de insight sao unicos'
    );

    assertI31_(
      'T114',
      insights.every(
        (
          item,
          index
        ) =>
          index === 0 ||
          insights[
            index - 1
          ].score >=
          item.score
      ),
      'insights sao ordenados por score'
    );

    assertI31_(
      'T115',
      insights.every(
        item =>
          [
            'Alta',
            'Media',
            'Baixa'
          ].includes(
            item.prioridade
          ) &&
          item.status ===
            'Ativo'
      ),
      'prioridades e status validos'
    );

    const positivo =
      gerarInsightsDeterministicosV31_({
        metricas: {
          receitas:
            5000,
          despesas:
            3500,
          resultado:
            1500,
          taxaPoupanca:
            0.30,
          categorias: []
        },
        padroes: {
          gastoAtual:
            1000,
          gastoAnteriorComparavel:
            1400,
          variacaoTotal:
            -0.2857,
          alertasOrcamento: [],
          anomalias: [],
          mudancasCategorias: [],
          tendenciaFatura:
            'Estavel'
        },
        comparativo: {
          maiorCategoria:
            null,
          participacaoMaiorCategoria:
            0
        }
      });

    assertI31_(
      'T116',
      positivo.some(
        item =>
          item.tipo ===
            'Positivo' &&
          item.titulo ===
            'Taxa de poupanca saudavel'
      ),
      'taxa de poupanca alta gera insight positivo'
    );

    assertI31_(
      'T117',
      positivo.some(
        item =>
          item.tipo ===
            'Positivo' &&
          item.titulo ===
            'Reducao do ritmo de gastos'
      ),
      'queda relevante de gastos gera insight positivo'
    );

    const semDados =
      gerarInsightsDeterministicosV31_({
        metricas: {
          receitas: 0,
          despesas: 0,
          resultado: 0,
          taxaPoupanca: 0,
          categorias: []
        },
        padroes: {
          gastoAtual: 0,
          gastoAnteriorComparavel: 0,
          variacaoTotal: null,
          alertasOrcamento: [],
          anomalias: [],
          mudancasCategorias: [],
          tendenciaFatura:
            'Dados insuficientes'
        },
        comparativo: {
          maiorCategoria:
            null,
          participacaoMaiorCategoria:
            0
        }
      });

    assertI31_(
      'T118',
      semDados.length ===
        1 &&
      semDados[0].titulo ===
        'Nenhum alerta relevante detectado',
      'ausencia de sinais gera insight neutro'
    );

    const live =
      atualizarInsights_();

    const ss =
      getFinanceSpreadsheet_();

    const sheet =
      ss.getSheetByName(
        FINANCE_AI.SHEETS.INSIGHTS
      );

    assertI31_(
      'T119',
      live.ok ===
        true &&
      !!sheet &&
      sheet
        .getRange(
          'A4'
        )
        .getDisplayValue() ===
        'ID' &&
      sheet
        .getRange(
          'L4'
        )
        .getDisplayValue() ===
        'Status',
      'aba Insights e schema foram criados'
    );

    const errors =
      sheet
        .getRange(
          1,
          1,
          Math.max(
            4,
            sheet.getLastRow()
          ),
          12
        )
        .getDisplayValues()
        .flat()
        .filter(
          value =>
            String(
              value || ''
            ).includes(
              '#ERROR!'
            )
        );

    assertI31_(
      'T120',
      live.total >=
        1 &&
      errors.length ===
        0,
      'atualizacao real grava insights sem #ERROR!'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 3.1',
        aprovados +
          '/16 testes aprovados.' +
          (
            aprovados === 16
              ? '\n\nFase 3.1 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 16,
      aprovados:
        aprovados,
      total:
        16,
      testes:
        testes
    };
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 3.1',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        16,
      testes:
        testes
    };
  }
}


function testarInsightsConversacionaisV32() {
  const testes = [];

  function assertI32_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id:
        id,
      ok:
        ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    const synthetic = [
      criarInsightV31_({
        prioridade:
          'Alta',
        ajusteScore:
          80,
        tipo:
          'Orcamento',
        titulo:
          'Orcamento excedido: Alimentacao',
        insight:
          'O limite foi ultrapassado.',
        evidencia:
          'Gasto R$ 1.200,00 • Limite R$ 1.000,00',
        recomendacao:
          'Reduza novos gastos nesta categoria.',
        fonte:
          'QA',
        referencia:
          'alimentacao'
      }),
      criarInsightV31_({
        prioridade:
          'Alta',
        ajusteScore:
          60,
        tipo:
          'Ritmo',
        titulo:
          'Ritmo de gastos acima do mes anterior',
        insight:
          'O gasto acumulado aumentou.',
        evidencia:
          'Atual R$ 2.000,00 • Anterior R$ 1.400,00',
        recomendacao:
          'Revise aumentos por categoria.',
        fonte:
          'QA',
        referencia:
          'ritmo'
      }),
      criarInsightV31_({
        prioridade:
          'Media',
        ajusteScore:
          40,
        tipo:
          'Anomalia',
        titulo:
          'Gasto fora do padrao: Compra QA',
        insight:
          'Lancamento acima da referencia.',
        evidencia:
          'Valor R$ 300,00 • Referencia R$ 80,00',
        recomendacao:
          'Confirme se o lancamento e esperado.',
        fonte:
          'QA',
        referencia:
          'compra-qa'
      }),
      criarInsightV31_({
        prioridade:
          'Media',
        ajusteScore:
          30,
        tipo:
          'Categoria',
        titulo:
          'Categoria em alta: Lazer',
        insight:
          'A categoria aumentou.',
        evidencia:
          'Atual R$ 400,00 • Anterior R$ 150,00',
        recomendacao:
          'Abra o detalhamento da categoria.',
        fonte:
          'QA',
        referencia:
          'lazer'
      }),
      criarInsightV31_({
        prioridade:
          'Baixa',
        ajusteScore:
          50,
        tipo:
          'Positivo',
        titulo:
          'Taxa de poupanca saudavel',
        insight:
          'A margem esta positiva.',
        evidencia:
          'Taxa de poupanca 25,0%',
        recomendacao:
          'Mantenha o ritmo.',
        fonte:
          'QA',
        referencia:
          'positivo'
      })
    ];

    const validation =
      validarTransacao_({
        operacao:
          'ConsultaInsights',
        consultaInsight:
          'Resumo'
      });

    assertI32_(
      'T121',
      validation.ok ===
        true,
      'ConsultaInsights e aceita pelo validador'
    );

    const maior =
      selecionarInsightsConversacionaisV32_(
        synthetic,
        'MaiorAlerta',
        5
      );

    assertI32_(
      'T122',
      maior.length ===
        1 &&
      maior[0].tipo ===
        'Orcamento',
      'MaiorAlerta retorna somente o alerta de maior score'
    );

    assertI32_(
      'T123',
      maior[0].tipo !==
        'Positivo',
      'MaiorAlerta nao escolhe insight positivo quando existe alerta'
    );

    const acimaNormal =
      selecionarInsightsConversacionaisV32_(
        synthetic,
        'GastosAcimaNormal',
        5
      );

    assertI32_(
      'T124',
      acimaNormal.some(
        item =>
          item.tipo ===
            'Anomalia'
      ) &&
      acimaNormal.some(
        item =>
          item.tipo ===
            'Ritmo'
      ),
      'GastosAcimaNormal seleciona sinais relevantes'
    );

    const economia =
      selecionarInsightsConversacionaisV32_(
        synthetic,
        'Economia',
        5
      );

    assertI32_(
      'T125',
      economia.some(
        item =>
          item.tipo ===
            'Orcamento'
      ) &&
      !economia.some(
        item =>
          item.tipo ===
            'Positivo'
      ),
      'Economia prioriza oportunidades de reducao de despesas'
    );

    const mudancas =
      selecionarInsightsConversacionaisV32_(
        synthetic,
        'MudancasMes',
        5
      );

    assertI32_(
      'T126',
      mudancas.some(
        item =>
          item.tipo ===
            'Ritmo'
      ) &&
      mudancas.some(
        item =>
          item.tipo ===
            'Categoria'
      ),
      'MudancasMes seleciona ritmo e categorias'
    );

    const positivos =
      selecionarInsightsConversacionaisV32_(
        synthetic,
        'Positivos',
        5
      );

    assertI32_(
      'T127',
      positivos.length ===
        1 &&
      positivos[0].tipo ===
        'Positivo',
      'Positivos retorna somente sinais positivos'
    );

    const resumo =
      selecionarInsightsConversacionaisV32_(
        synthetic,
        'Resumo',
        3
      );

    assertI32_(
      'T128',
      resumo.length ===
        3 &&
      resumo[0].score >=
        resumo[1].score &&
      resumo[1].score >=
        resumo[2].score,
      'Resumo respeita limite e ordenacao por score'
    );

    const semPositivo =
      selecionarInsightsConversacionaisV32_(
        synthetic.filter(
          item =>
            item.tipo !==
              'Positivo'
        ),
        'Positivos',
        5
      );

    assertI32_(
      'T129',
      semPositivo.length ===
        0,
      'consulta sem correspondencia nao inventa insight'
    );

    const fallback =
      respostaDeterministicaInsightsV32_(
        'MaiorAlerta',
        maior,
        {
          statusFinanceiro:
            'Atencao'
        }
      );

    assertI32_(
      'T130',
      fallback.includes(
        maior[0].evidencia
      ) &&
      fallback.includes(
        maior[0].recomendacao
      ),
      'fallback preserva evidencia e acao do motor'
    );

    const copyBefore =
      JSON.stringify(
        synthetic
      );

    selecionarInsightsConversacionaisV32_(
      synthetic,
      'Economia',
      2
    );

    assertI32_(
      'T131',
      JSON.stringify(
        synthetic
      ) ===
        copyBefore,
      'selecao nao altera a lista de insights de origem'
    );

    const prompt =
      montarPromptInsightsV32_(
        'MaiorAlerta',
        'Qual meu maior alerta?',
        maior,
        {
          statusFinanceiro:
            'Atencao',
          resultado:
            -100
        }
      );

    assertI32_(
      'T132',
      prompt.systemText.includes(
        'EXCLUSIVAMENTE'
      ) &&
      prompt.systemText.includes(
        'Nao invente numeros'
      ) &&
      prompt.userText.includes(
        maior[0].id
      ),
      'prompt da narrativa e explicitamente ancorado nos dados'
    );

    const deterministicResumo =
      resumoDeterministicoInsightsV32_({
        mesReferencia:
          new Date(
            2026,
            8,
            1
          ),
        metricas: {
          receitas:
            3000,
          despesas:
            2500,
          resultado:
            500,
          taxaPoupanca:
            0.1667
        },
        comparativo: {
          statusFinanceiro:
            'Estavel',
          maiorCategoria: {
            categoria:
              'Alimentacao',
            valor:
              900
          },
          participacaoMaiorCategoria:
            0.36
        },
        padroes: {
          gastoAtual:
            1200,
          gastoAnteriorComparavel:
            1000,
          variacaoTotal:
            0.2
        }
      });

    assertI32_(
      'T133',
      deterministicResumo.competencia ===
        '2026-09' &&
      deterministicResumo.resultado ===
        500 &&
      deterministicResumo.statusFinanceiro ===
        'Estavel',
      'resumo deterministico preserva os dados financeiros'
    );

    const invalid =
      validarTransacao_({
        operacao:
          'ConsultaInsights',
        consultaInsight:
          'Inventado'
      });

    assertI32_(
      'T134',
      invalid.ok ===
        false,
      'tipo de consulta de insight invalido e bloqueado'
    );

    const emptyText =
      respostaDeterministicaInsightsV32_(
        'Positivos',
        [],
        {}
      );

    assertI32_(
      'T135',
      emptyText.includes(
        'Nao identifiquei'
      ) &&
      !emptyText.includes(
        'R$'
      ),
      'sem dados a resposta admite falta de evidencia'
    );

    const liveContext =
      montarContextoInsightsV31_();

    const liveInsights =
      gerarInsightsDeterministicosV31_(
        liveContext
      );

    const liveSelected =
      selecionarInsightsConversacionaisV32_(
        liveInsights,
        'Resumo',
        5
      );

    assertI32_(
      'T136',
      liveInsights.length >=
        1 &&
      liveSelected.length >=
        1 &&
      liveSelected.every(
        item =>
          !!item.id &&
          !!item.evidencia &&
          !!item.recomendacao
      ),
      'dados reais geram base conversacional rastreavel'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 3.2',
        aprovados +
          '/16 testes aprovados.' +
          (
            aprovados === 16
              ? '\n\nFase 3.2 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 16,
      aprovados:
        aprovados,
      total:
        16,
      testes:
        testes
    };
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 3.2',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        16,
      testes:
        testes
    };
  }
}



// ===================================================================
// FINANCE AI LITE v1.2 - FASE 4.1
// Motor deterministico de alertas
// Escopo: Orcamento, Fatura, Assinatura e Meta
// Sem persistencia/historico nesta fase.
// ===================================================================

function prioridadeAlertaV41_(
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

function pesoPrioridadeAlertaV41_(
  prioridade
) {
  const p =
    prioridadeAlertaV41_(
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

function inicioDiaV41_(
  date
) {
  const d =
    date instanceof Date &&
    !isNaN(
      date.getTime()
    )
      ? date
      : new Date();

  return new Date(
    d.getFullYear(),
    d.getMonth(),
    d.getDate(),
    12,
    0,
    0
  );
}

function parseDataCivilV41_(
  value
) {
  if (
    value instanceof Date &&
    !isNaN(
      value.getTime()
    )
  ) {
    return inicioDiaV41_(
      value
    );
  }

  const text =
    String(
      value || ''
    ).trim();

  const iso =
    text.match(
      /^(\d{4})-(\d{2})-(\d{2})$/
    );

  if (iso) {
    const d =
      new Date(
        Number(
          iso[1]
        ),
        Number(
          iso[2]
        ) - 1,
        Number(
          iso[3]
        ),
        12,
        0,
        0
      );

    return isNaN(
      d.getTime()
    )
      ? null
      : d;
  }

  return null;
}

function diasEntreCivilV41_(
  dataReferencia,
  dataEvento
) {
  const ref =
    inicioDiaV41_(
      dataReferencia
    );

  const evento =
    parseDataCivilV41_(
      dataEvento
    );

  if (!evento) {
    return null;
  }

  const refUtc =
    Date.UTC(
      ref.getFullYear(),
      ref.getMonth(),
      ref.getDate()
    );

  const eventoUtc =
    Date.UTC(
      evento.getFullYear(),
      evento.getMonth(),
      evento.getDate()
    );

  return Math.round(
    (
      eventoUtc -
      refUtc
    ) /
    86400000
  );
}

function competenciaAlertaV41_(
  date
) {
  const d =
    inicioDiaV41_(
      date
    );

  return Utilities.formatDate(
    d,
    FINANCE_AI.TIMEZONE,
    'yyyy-MM'
  );
}

function hashAlertaV41_(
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
    .map(byte =>
      (
        (
          byte +
          256
        ) %
        256
      )
        .toString(
          16
        )
        .padStart(
          2,
          '0'
        )
    )
    .join('')
    .toUpperCase();
}

function criarAlertaV41_(
  data
) {
  const prioridade =
    prioridadeAlertaV41_(
      data.prioridade
    );

  const chave =
    String(
      data.chave ||
      [
        data.tipo,
        data.entidadeId ||
          data.entidade,
        data.referencia
      ].join(
        '|'
      )
    );

  const dias =
    data.diasRestantes ===
      null ||
    data.diasRestantes ===
      undefined
      ? null
      : Number(
          data.diasRestantes
        );

  const ajusteUrgencia =
    dias === null
      ? 0
      : (
          dias < 0
            ? 90
            : (
                dias === 0
                  ? 80
                  : (
                      dias <= 3
                        ? 60
                        : (
                            dias <= 7
                              ? 30
                              : 0
                          )
                    )
              )
        );

  return {
    id:
      'ALT-' +
      hashAlertaV41_(
        chave
      ),
    chave:
      chave,
    geradoEm:
      new Date(),
    tipo:
      String(
        data.tipo ||
        'Geral'
      ),
    prioridade:
      prioridade,
    score:
      pesoPrioridadeAlertaV41_(
        prioridade
      ) +
      Math.max(
        0,
        Math.min(
          99,
          Number(
            data.ajusteScore ||
            0
          ) +
          ajusteUrgencia
        )
      ),
    urgencia:
      String(
        data.urgencia ||
        'Acompanhar'
      ),
    titulo:
      String(
        data.titulo ||
        'Alerta financeiro'
      ),
    mensagem:
      String(
        data.mensagem ||
        ''
      ),
    evidencia:
      String(
        data.evidencia ||
        ''
      ),
    acao:
      String(
        data.acao ||
        ''
      ),
    entidade:
      String(
        data.entidade ||
        ''
      ),
    entidadeId:
      String(
        data.entidadeId ||
        ''
      ),
    referencia:
      String(
        data.referencia ||
        ''
      ),
    dataEvento:
      parseDataCivilV41_(
        data.dataEvento
      ),
    diasRestantes:
      dias,
    valor:
      Number(
        data.valor || 0
      ),
    status:
      'Ativo'
  };
}

function formatarDataAlertaV41_(
  date
) {
  const d =
    parseDataCivilV41_(
      date
    );

  return d
    ? Utilities.formatDate(
        d,
        FINANCE_AI.TIMEZONE,
        'dd/MM/yyyy'
      )
    : '';
}

function gerarAlertasOrcamentoV41_(
  orcamentos,
  dataReferencia
) {
  const ref =
    inicioDiaV41_(
      dataReferencia
    );

  const competencia =
    competenciaAlertaV41_(
      ref
    );

  return (
    Array.isArray(
      orcamentos
    )
      ? orcamentos
      : []
  )
    .filter(item =>
      item &&
      String(
        item.categoria || ''
      ).trim() &&
      Number(
        item.orcamento || 0
      ) > 0
    )
    .map(item => {
      const limite =
        Number(
          item.orcamento || 0
        );

      const gasto =
        Number(
          item.gasto || 0
        );

      const uso =
        limite > 0
          ? gasto /
            limite
          : 0;

      if (
        uso <= 1 &&
        uso < 0.90
      ) {
        return null;
      }

      const acima =
        uso > 1;

      return criarAlertaV41_({
        chave:
          [
            'Orcamento',
            competencia,
            normalizarTexto_(
              item.categoria
            )
          ].join(
            '|'
          ),
        tipo:
          'Orcamento',
        prioridade:
          acima
            ? 'Alta'
            : 'Media',
        ajusteScore:
          Math.min(
            99,
            Math.round(
              uso * 50
            )
          ),
        urgencia:
          acima
            ? 'Agora'
            : 'Acompanhar',
        titulo:
          acima
            ? (
                'Orcamento excedido: ' +
                item.categoria
              )
            : (
                'Orcamento proximo do limite: ' +
                item.categoria
              ),
        mensagem:
          acima
            ? 'O gasto da categoria ultrapassou o limite mensal definido.'
            : 'A categoria ja consumiu pelo menos 90% do limite mensal.',
        evidencia:
          'Gasto ' +
          formatarDinheiroInsightV31_(
            gasto
          ) +
          ' • Limite ' +
          formatarDinheiroInsightV31_(
            limite
          ) +
          ' • Uso ' +
          formatarPercentualInsightV31_(
            uso
          ),
        acao:
          acima
            ? 'Revise novos gastos nesta categoria antes do fechamento do mes.'
            : 'Acompanhe os proximos lancamentos para evitar ultrapassar o limite.',
        entidade:
          item.categoria,
        entidadeId:
          normalizarTexto_(
            item.categoria
          ),
        referencia:
          competencia,
        valor:
          gasto
      });
    })
    .filter(
      Boolean
    );
}

function gerarAlertasFaturaV41_(
  faturas,
  dataReferencia
) {
  const ref =
    inicioDiaV41_(
      dataReferencia
    );

  return (
    Array.isArray(
      faturas
    )
      ? faturas
      : []
  )
    .map(item => {
      const saldo =
        Number(
          item &&
          item.saldo ||
          0
        );

      if (
        !item ||
        !item.cartao ||
        saldo <= 0
      ) {
        return null;
      }

      const vencimento =
        parseDataCivilV41_(
          item.vencimento
        );

      if (!vencimento) {
        return null;
      }

      const dias =
        diasEntreCivilV41_(
          ref,
          vencimento
        );

      if (
        dias === null ||
        dias > 7
      ) {
        return null;
      }

      let prioridade =
        'Media';

      let urgencia =
        'Esta semana';

      let titulo =
        'Fatura vence nesta semana: ' +
        item.cartao;

      let mensagem =
        'Existe saldo pendente com vencimento nos proximos 7 dias.';

      if (
        dias < 0
      ) {
        prioridade =
          'Alta';

        urgencia =
          'Agora';

        titulo =
          'Fatura vencida: ' +
          item.cartao;

        mensagem =
          'Existe saldo de fatura em atraso.';
      } else if (
        dias === 0
      ) {
        prioridade =
          'Alta';

        urgencia =
          'Agora';

        titulo =
          'Fatura vence hoje: ' +
          item.cartao;

        mensagem =
          'Existe saldo pendente com vencimento hoje.';
      } else if (
        dias <= 3
      ) {
        prioridade =
          'Alta';

        urgencia =
          'Proximos 3 dias';

        titulo =
          'Fatura proxima do vencimento: ' +
          item.cartao;

        mensagem =
          'Existe saldo pendente com vencimento em ate 3 dias.';
      }

      return criarAlertaV41_({
        chave:
          [
            'Fatura',
            normalizarTexto_(
              item.cartao
            ),
            String(
              item.competencia || ''
            )
          ].join(
            '|'
          ),
        tipo:
          'Fatura',
        prioridade:
          prioridade,
        urgencia:
          urgencia,
        titulo:
          titulo,
        mensagem:
          mensagem,
        evidencia:
          'Saldo ' +
          formatarDinheiroInsightV31_(
            saldo
          ) +
          ' • Vencimento ' +
          formatarDataAlertaV41_(
            vencimento
          ) +
          (
            dias < 0
              ? (
                  ' • Atraso ' +
                  Math.abs(
                    dias
                  ) +
                  ' dia(s)'
                )
              : (
                  ' • Faltam ' +
                  dias +
                  ' dia(s)'
                )
          ),
        acao:
          'Confirme se o pagamento esta programado e se a conta de pagamento tem saldo suficiente.',
        entidade:
          item.cartao,
        entidadeId:
          normalizarTexto_(
            item.cartao
          ),
        referencia:
          String(
            item.competencia || ''
          ),
        dataEvento:
          vencimento,
        diasRestantes:
          dias,
        valor:
          saldo
      });
    })
    .filter(
      Boolean
    );
}

function gerarAlertasAssinaturaV41_(
  assinaturas,
  dataReferencia
) {
  const ref =
    inicioDiaV41_(
      dataReferencia
    );

  return (
    Array.isArray(
      assinaturas
    )
      ? assinaturas
      : []
  )
    .filter(
      assinaturaAtiva_
    )
    .map(item => {
      if (
        !item.proxima ||
        Number(
          item.valor || 0
        ) <= 0
      ) {
        return null;
      }

      const dias =
        diasEntreCivilV41_(
          ref,
          item.proxima
        );

      if (
        dias === null ||
        dias < 0 ||
        dias > 7
      ) {
        return null;
      }

      let prioridade =
        'Baixa';

      let urgencia =
        'Esta semana';

      if (
        dias === 0
      ) {
        prioridade =
          'Alta';

        urgencia =
          'Agora';
      } else if (
        dias <= 3
      ) {
        prioridade =
          'Media';

        urgencia =
          'Proximos 3 dias';
      }

      return criarAlertaV41_({
        chave:
          [
            'Assinatura',
            item.id ||
              normalizarTexto_(
                item.servico
              ),
            formatarDataAlertaV41_(
              item.proxima
            )
          ].join(
            '|'
          ),
        tipo:
          'Assinatura',
        prioridade:
          prioridade,
        urgencia:
          urgencia,
        titulo:
          dias === 0
            ? (
                'Assinatura cobra hoje: ' +
                item.servico
              )
            : (
                'Assinatura proxima: ' +
                item.servico
              ),
        mensagem:
          dias === 0
            ? 'A proxima cobranca recorrente esta prevista para hoje.'
            : 'Existe uma cobranca recorrente prevista nos proximos 7 dias.',
        evidencia:
          'Valor ' +
          formatarDinheiroInsightV31_(
            item.valor
          ) +
          ' • Proxima cobranca ' +
          formatarDataAlertaV41_(
            item.proxima
          ) +
          ' • ' +
          (
            dias === 0
              ? 'Hoje'
              : (
                  'Faltam ' +
                  dias +
                  ' dia(s)'
                )
          ),
        acao:
          'Confirme se a assinatura continua necessaria e se a forma de pagamento esta disponivel.',
        entidade:
          item.servico,
        entidadeId:
          item.id ||
          normalizarTexto_(
            item.servico
          ),
        referencia:
          item.frequencia,
        dataEvento:
          item.proxima,
        diasRestantes:
          dias,
        valor:
          item.valor
      });
    })
    .filter(
      Boolean
    );
}

function progressoEsperadoMetaV41_(
  meta,
  dataReferencia
) {
  if (
    !meta ||
    !(meta.dataAlvo instanceof Date) ||
    !(meta.criadoEm instanceof Date)
  ) {
    return null;
  }

  const inicio =
    inicioDiaV41_(
      meta.criadoEm
    );

  const alvo =
    inicioDiaV41_(
      meta.dataAlvo
    );

  const ref =
    inicioDiaV41_(
      dataReferencia
    );

  const total =
    diasEntreCivilV41_(
      inicio,
      alvo
    );

  if (
    total === null ||
    total <= 0
  ) {
    return null;
  }

  const transcorridos =
    diasEntreCivilV41_(
      inicio,
      ref
    );

  if (
    transcorridos === null
  ) {
    return null;
  }

  return Math.max(
    0,
    Math.min(
      1,
      transcorridos /
      total
    )
  );
}

function gerarAlertasMetaV41_(
  metas,
  dataReferencia
) {
  const ref =
    inicioDiaV41_(
      dataReferencia
    );

  return (
    Array.isArray(
      metas
    )
      ? metas
      : []
  )
    .filter(
      metaAtiva_
    )
    .map(meta => {
      const alvo =
        Number(
          meta.valorAlvo || 0
        );

      const acumulado =
        Number(
          meta.acumulado || 0
        );

      if (
        alvo <= 0 ||
        acumulado >= alvo ||
        !(meta.dataAlvo instanceof Date)
      ) {
        return null;
      }

      const dias =
        diasEntreCivilV41_(
          ref,
          meta.dataAlvo
        );

      if (
        dias === null
      ) {
        return null;
      }

      const progresso =
        Math.max(
          0,
          Math.min(
            1,
            acumulado /
            alvo
          )
        );

      const esperado =
        progressoEsperadoMetaV41_(
          meta,
          ref
        );

      const restante =
        Math.max(
          0,
          alvo -
          acumulado
        );

      const aporteMensal =
        calcularAporteMensalMeta_(
          meta,
          ref
        );

      let prioridade = '';
      let urgencia = '';
      let motivo = '';

      if (
        dias < 0
      ) {
        prioridade =
          'Alta';

        urgencia =
          'Agora';

        motivo =
          'A data alvo passou e a meta ainda nao foi concluida.';
      } else if (
        dias <= 30 &&
        progresso < 0.90
      ) {
        prioridade =
          'Alta';

        urgencia =
          dias <= 7
            ? 'Agora'
            : 'Este mes';

        motivo =
          'A meta esta a menos de 30 dias do prazo e ainda possui valor relevante em aberto.';
      } else if (
        esperado !== null &&
        progresso +
          0.10 <
          esperado
      ) {
        prioridade =
          (
            esperado -
            progresso >=
            0.25
          )
            ? 'Alta'
            : 'Media';

        urgencia =
          dias <= 60
            ? 'Este mes'
            : 'Acompanhar';

        motivo =
          'O progresso acumulado esta abaixo do progresso esperado para o tempo ja transcorrido.';
      } else if (
        dias <= 60 &&
        progresso < 0.70
      ) {
        prioridade =
          'Media';

        urgencia =
          'Este mes';

        motivo =
          'A meta esta a ate 60 dias do prazo e ainda tem menos de 70% concluido.';
      } else {
        return null;
      }

      return criarAlertaV41_({
        chave:
          [
            'Meta',
            meta.id
          ].join(
            '|'
          ),
        tipo:
          'Meta',
        prioridade:
          prioridade,
        ajusteScore:
          esperado === null
            ? 0
            : Math.min(
                99,
                Math.max(
                  0,
                  Math.round(
                    (
                      esperado -
                      progresso
                    ) *
                    100
                  )
                )
              ),
        urgencia:
          urgencia,
        titulo:
          dias < 0
            ? (
                'Meta atrasada: ' +
                meta.nome
              )
            : (
                'Meta em risco: ' +
                meta.nome
              ),
        mensagem:
          motivo,
        evidencia:
          'Progresso ' +
          formatarPercentualInsightV31_(
            progresso
          ) +
          (
            esperado === null
              ? ''
              : (
                  ' • Esperado ' +
                  formatarPercentualInsightV31_(
                    esperado
                  )
                )
          ) +
          ' • Restante ' +
          formatarDinheiroInsightV31_(
            restante
          ) +
          ' • Prazo ' +
          formatarDataAlertaV41_(
            meta.dataAlvo
          ) +
          (
            aporteMensal === null
              ? ''
              : (
                  ' • Aporte mensal necessario ' +
                  formatarDinheiroInsightV31_(
                    aporteMensal
                  )
                )
          ),
        acao:
          'Revise o ritmo de aportes da meta e confirme se o prazo e o valor alvo continuam realistas.',
        entidade:
          meta.nome,
        entidadeId:
          meta.id,
        referencia:
          meta.prioridade,
        dataEvento:
          meta.dataAlvo,
        diasRestantes:
          dias,
        valor:
          restante
      });
    })
    .filter(
      Boolean
    );
}

function deduplicarAlertasV41_(
  alertas
) {
  const map = {};

  (
    Array.isArray(
      alertas
    )
      ? alertas
      : []
  ).forEach(alerta => {
    if (!alerta) {
      return;
    }

    const key =
      alerta.id ||
      alerta.chave;

    if (
      !map[key] ||
      Number(
        alerta.score || 0
      ) >
      Number(
        map[key].score || 0
      )
    ) {
      map[key] =
        alerta;
    }
  });

  return Object.keys(
    map
  ).map(
    key =>
      map[key]
  );
}

function ordenarAlertasV41_(
  alertas
) {
  return (
    Array.isArray(
      alertas
    )
      ? alertas.slice()
      : []
  ).sort(
    (
      a,
      b
    ) => {
      const scoreDiff =
        Number(
          b.score || 0
        ) -
        Number(
          a.score || 0
        );

      if (
        scoreDiff !== 0
      ) {
        return scoreDiff;
      }

      const aDias =
        a.diasRestantes ===
          null ||
        a.diasRestantes ===
          undefined
          ? 99999
          : Number(
              a.diasRestantes
            );

      const bDias =
        b.diasRestantes ===
          null ||
        b.diasRestantes ===
          undefined
          ? 99999
          : Number(
              b.diasRestantes
            );

      if (
        aDias !==
        bDias
      ) {
        return (
          aDias -
          bDias
        );
      }

      return String(
        a.titulo || ''
      ).localeCompare(
        String(
          b.titulo || ''
        )
      );
    }
  );
}

function fontesAlertasAtuaisV41_(
  dataReferencia
) {
  const ref =
    inicioDiaV41_(
      dataReferencia
    );

  const metricas =
    metricasDashboardV2_(
      ref,
      {}
    );

  return {
    orcamentos:
      obterOrcamentosDashboardV22_(
        metricas
      ),
    faturas:
      obterFaturasSnapshot_(),
    assinaturas:
      lerAssinaturas_(),
    metas:
      lerMetas_()
  };
}

function gerarAlertasV41_(
  dataReferencia,
  fontes
) {
  const ref =
    inicioDiaV41_(
      dataReferencia ||
      new Date()
    );

  const data =
    fontes ||
    fontesAlertasAtuaisV41_(
      ref
    );

  const alertas = []
    .concat(
      gerarAlertasOrcamentoV41_(
        data.orcamentos || [],
        ref
      )
    )
    .concat(
      gerarAlertasFaturaV41_(
        data.faturas || [],
        ref
      )
    )
    .concat(
      gerarAlertasAssinaturaV41_(
        data.assinaturas || [],
        ref
      )
    )
    .concat(
      gerarAlertasMetaV41_(
        data.metas || [],
        ref
      )
    );

  return ordenarAlertasV41_(
    deduplicarAlertasV41_(
      alertas
    )
  );
}

function obterAlertasAtuaisV41() {
  const agora =
    new Date();

  const alertas =
    gerarAlertasV41_(
      agora
    );

  return {
    ok: true,
    versao:
      FINANCE_AI.VERSION,
    geradoEm:
      Utilities.formatDate(
        agora,
        FINANCE_AI.TIMEZONE,
        'dd/MM/yyyy HH:mm'
      ),
    total:
      alertas.length,
    altas:
      alertas.filter(
        item =>
          item.prioridade ===
          'Alta'
      ).length,
    medias:
      alertas.filter(
        item =>
          item.prioridade ===
          'Media'
      ).length,
    baixas:
      alertas.filter(
        item =>
          item.prioridade ===
          'Baixa'
      ).length,
    alertas:
      alertas.map(item => ({
        id:
          item.id,
        chave:
          item.chave,
        tipo:
          item.tipo,
        prioridade:
          item.prioridade,
        score:
          item.score,
        urgencia:
          item.urgencia,
        titulo:
          item.titulo,
        mensagem:
          item.mensagem,
        evidencia:
          item.evidencia,
        acao:
          item.acao,
        entidade:
          item.entidade,
        entidadeId:
          item.entidadeId,
        referencia:
          item.referencia,
        dataEvento:
          item.dataEvento instanceof
            Date
            ? Utilities.formatDate(
                item.dataEvento,
                FINANCE_AI.TIMEZONE,
                'yyyy-MM-dd'
              )
            : '',
        diasRestantes:
          item.diasRestantes,
        valor:
          item.valor,
        status:
          item.status
      }))
  };
}


function testarInsightsProativosV33() {
  const testes = [];

  function assertI33_(
    id,
    condicao,
    detalhe
  ) {
    const ok =
      !!condicao;

    testes.push({
      id:
        id,
      ok:
        ok,
      detalhe:
        detalhe || ''
    });

    if (!ok) {
      throw new Error(
        id +
        ' falhou: ' +
        (
          detalhe ||
          'condicao nao atendida'
        )
      );
    }
  }

  try {
    const synthetic = [
      criarInsightV31_({
        prioridade:
          'Alta',
        ajusteScore:
          90,
        tipo:
          'Orcamento',
        titulo:
          'Orcamento excedido QA',
        insight:
          'Limite ultrapassado.',
        evidencia:
          'Gasto R$ 1.200,00 • Limite R$ 1.000,00',
        recomendacao:
          'Reduza novos gastos nesta categoria.',
        fonte:
          'QA',
        referencia:
          'alimentacao'
      }),
      criarInsightV31_({
        prioridade:
          'Alta',
        ajusteScore:
          70,
        tipo:
          'Anomalia',
        titulo:
          'Anomalia QA',
        insight:
          'Gasto acima do historico.',
        evidencia:
          'Valor R$ 300,00 • Referencia R$ 80,00',
        recomendacao:
          'Confirme se o gasto era esperado.',
        fonte:
          'QA',
        referencia:
          'anomalia'
      }),
      criarInsightV31_({
        prioridade:
          'Media',
        ajusteScore:
          50,
        tipo:
          'Categoria',
        titulo:
          'Categoria em alta QA',
        insight:
          'Categoria aumentou.',
        evidencia:
          'Atual R$ 500,00 • Anterior R$ 250,00',
        recomendacao:
          'Revise os lancamentos da categoria.',
        fonte:
          'QA',
        referencia:
          'lazer'
      }),
      criarInsightV31_({
        prioridade:
          'Media',
        ajusteScore:
          30,
        tipo:
          'Categoria',
        titulo:
          'Outra categoria QA',
        insight:
          'Outra categoria aumentou.',
        evidencia:
          'Atual R$ 300,00 • Anterior R$ 200,00',
        recomendacao:
          'Revise os lancamentos.',
        fonte:
          'QA',
        referencia:
          'compras'
      }),
      criarInsightV31_({
        prioridade:
          'Baixa',
        ajusteScore:
          80,
        tipo:
          'Positivo',
        titulo:
          'Positivo QA',
        insight:
          'Boa poupanca.',
        evidencia:
          'Taxa 25,0%',
        recomendacao:
          'Mantenha o ritmo.',
        fonte:
          'QA',
        referencia:
          'positivo'
      })
    ];

    const top3 =
      priorizarInsightsProativosV33_(
        synthetic,
        3
      );

    assertI33_(
      'T137',
      top3.length ===
        3,
      'Top 3 retorna tres prioridades'
    );

    assertI33_(
      'T138',
      top3[0].tipo ===
        'Orcamento' &&
      top3[0].score >=
        top3[1].score,
      'ordenacao preserva score/prioridade'
    );

    assertI33_(
      'T139',
      top3.every(
        item =>
          item.tipo !==
            'Positivo'
      ),
      'alertas sao priorizados sobre positivos quando existem'
    );

    assertI33_(
      'T140',
      top3[0].urgencia ===
        'Agora',
      'alerta alto critico recebe urgencia Agora'
    );

    assertI33_(
      'T141',
      top3[2].urgencia ===
        'Esta semana',
      'prioridade media recebe horizonte Esta semana'
    );

    assertI33_(
      'T142',
      top3[0].impacto ===
        'Alto' &&
      top3[2].impacto ===
        'Medio',
      'impacto deriva da prioridade'
    );

    assertI33_(
      'T143',
      top3.every(
        item =>
          !!item.acao &&
          !!item.evidencia &&
          !!item.comando
      ),
      'prioridade proativa inclui evidencia, acao e comando'
    );

    const original =
      JSON.stringify(
        synthetic
      );

    priorizarInsightsProativosV33_(
      synthetic,
      3
    );

    assertI33_(
      'T144',
      JSON.stringify(
        synthetic
      ) ===
        original,
      'priorizacao nao muta insights de origem'
    );

    const positiveOnly =
      priorizarInsightsProativosV33_(
        synthetic.filter(
          item =>
            item.tipo ===
              'Positivo'
        ),
        3
      );

    assertI33_(
      'T145',
      positiveOnly.length ===
        1 &&
      positiveOnly[0].tipo ===
        'Positivo' &&
      positiveOnly[0].urgencia ===
        'Acompanhar',
      'cenario sem alerta usa insight positivo informativo'
    );

    assertI33_(
      'T146',
      comandoInsightV33_({
        tipo:
          'Anomalia'
      }).includes(
        'normal'
      ) &&
      comandoInsightV33_({
        tipo:
          'Orcamento'
      }).includes(
        'economizar'
      ),
      'comandos conversacionais sao mapeados por tipo'
    );

    const longAction =
      acaoCurtaInsightV33_({
        recomendacao:
          'A'.repeat(
            250
          )
      });

    assertI33_(
      'T147',
      longAction.length <=
        180,
      'acao curta respeita limite de tamanho'
    );

    const live =
      obterInsightsProativosV33_();

    assertI33_(
      'T148',
      live.ok ===
        true &&
      live.top3.length >=
        1 &&
      live.top3.length <=
        3,
      'dados reais geram prioridades proativas'
    );

    const web =
      obterInsightsProativosWebV33();

    assertI33_(
      'T149',
      web.ok ===
        true &&
      typeof web.geradoEm ===
        'string' &&
      Array.isArray(
        web.top3
      ),
      'payload Web e serializavel'
    );

    const ss =
      getFinanceSpreadsheet_();

    const sheet =
      getOrCreateSheet_(
        ss,
        FINANCE_AI.SHEETS.DASHBOARD
      );

    atualizarDashboardV2_();

    assertI33_(
      'T150',
      sheet
        .getRange(
          'A40'
        )
        .getDisplayValue() ===
        'Top 3 prioridades financeiras',
      'Dashboard exibe secao proativa'
    );

    assertI33_(
      'T151',
      sheet
        .getRange(
          'A41'
        )
        .getDisplayValue()
        .length > 0 &&
      sheet
        .getRange(
          'A42'
        )
        .getDisplayValue()
        .length > 0,
      'primeiro card de prioridade possui urgencia e titulo'
    );

    assertI33_(
      'T152',
      sheet
        .getRange(
          'A46'
        )
        .getDisplayValue() ===
        'Graficos e tendencias' &&
      quantidadeGraficosDashboardV2_(
        sheet
      ) ===
        4,
      'graficos foram reposicionados e preservados'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 3.3',
        aprovados +
          '/16 testes aprovados.' +
          (
            aprovados === 16
              ? '\n\nFase 3.3 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 16,
      aprovados:
        aprovados,
      total:
        16,
      testes:
        testes
    };
  } catch (e) {
    testes.push({
      id:
        'ERRO',
      ok:
        false,
      detalhe:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    });

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 3.3',
        'Teste interrompido.\n\n' +
          String(
            e &&
            e.message
              ? e.message
              : e
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok: false,
      aprovados:
        testes.filter(
          teste =>
            teste.ok
        ).length,
      total:
        16,
      testes:
        testes
    };
  }
}



// ===================================================================
// FINANCE AI LITE v1.2 - FASE 4.2
// Central persistente de alertas + status + historico
// ===================================================================

function configurarAlertas_(
  sheet
) {
  const headers = [
    'ID',
    'Chave',
    'Tipo',
    'Prioridade',
    'Score',
    'Urgencia',
    'Titulo',
    'Mensagem',
    'Evidencia',
    'Acao',
    'Entidade',
    'Entidade ID',
    'Referencia',
    'Data evento',
    'Dias restantes',
    'Valor',
    'Status',
    'Primeira deteccao',
    'Ultima deteccao',
    'Ultima resolucao',
    'Reaberto em',
    'Ocorrencias',
    'Atualizado em'
  ];

  sheet
    .getRange(
      1,
      1,
      1,
      headers.length
    )
    .setValues([
      headers
    ]);

  formatHeader_(
    sheet.getRange(
      1,
      1,
      1,
      headers.length
    )
  );

  sheet.setFrozenRows(
    1
  );

  sheet
    .getRange(
      'N:N'
    )
    .setNumberFormat(
      'dd/MM/yyyy'
    );

  sheet
    .getRange(
      'P:P'
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  [
    'R:R',
    'S:S',
    'T:T',
    'U:U',
    'W:W'
  ].forEach(rangeA1 => {
    sheet
      .getRange(
        rangeA1
      )
      .setNumberFormat(
        'dd/MM/yyyy HH:mm'
      );
  });

  const widths = [
    150,
    250,
    110,
    95,
    70,
    115,
    240,
    320,
    340,
    340,
    170,
    150,
    160,
    110,
    100,
    110,
    95,
    145,
    145,
    145,
    145,
    90,
    145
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
      'G:M'
    )
    .setWrap(
      true
    );
}

function configurarHistoricoAlertas_(
  sheet
) {
  const headers = [
    'ID evento',
    'Data',
    'Alerta ID',
    'Chave',
    'Evento',
    'Tipo',
    'Prioridade',
    'Status anterior',
    'Status novo',
    'Titulo',
    'Evidencia',
    'Detalhe'
  ];

  sheet
    .getRange(
      1,
      1,
      1,
      headers.length
    )
    .setValues([
      headers
    ]);

  formatHeader_(
    sheet.getRange(
      1,
      1,
      1,
      headers.length
    )
  );

  sheet.setFrozenRows(
    1
  );

  sheet
    .getRange(
      'B:B'
    )
    .setNumberFormat(
      'dd/MM/yyyy HH:mm'
    );

  const widths = [
    150,
    145,
    150,
    250,
    110,
    110,
    95,
    110,
    110,
    240,
    340,
    320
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
      'J:L'
    )
    .setWrap(
      true
    );
}

function mapearLinhaCentralAlertaV42_(
  row,
  rowNumber
) {
  return {
    rowNumber:
      rowNumber,
    id:
      String(
        row[0] || ''
      ),
    chave:
      String(
        row[1] || ''
      ),
    tipo:
      String(
        row[2] || ''
      ),
    prioridade:
      String(
        row[3] || ''
      ),
    score:
      Number(
        row[4] || 0
      ),
    urgencia:
      String(
        row[5] || ''
      ),
    titulo:
      String(
        row[6] || ''
      ),
    mensagem:
      String(
        row[7] || ''
      ),
    evidencia:
      String(
        row[8] || ''
      ),
    acao:
      String(
        row[9] || ''
      ),
    entidade:
      String(
        row[10] || ''
      ),
    entidadeId:
      String(
        row[11] || ''
      ),
    referencia:
      String(
        row[12] || ''
      ),
    dataEvento:
      row[13] instanceof Date
        ? row[13]
        : parseDataCivilV41_(
            row[13]
          ),
    diasRestantes:
      row[14] === '' ||
      row[14] === null ||
      row[14] === undefined
        ? null
        : Number(
            row[14]
          ),
    valor:
      Number(
        row[15] || 0
      ),
    status:
      String(
        row[16] || ''
      ) ||
      'Ativo',
    primeiraDeteccao:
      row[17] instanceof Date
        ? row[17]
        : null,
    ultimaDeteccao:
      row[18] instanceof Date
        ? row[18]
        : null,
    ultimaResolucao:
      row[19] instanceof Date
        ? row[19]
        : null,
    reabertoEm:
      row[20] instanceof Date
        ? row[20]
        : null,
    ocorrencias:
      Math.max(
        1,
        Number(
          row[21] || 1
        )
      ),
    atualizadoEm:
      row[22] instanceof Date
        ? row[22]
        : null
  };
}

function linhaCentralAlertaV42_(
  item
) {
  return [
    item.id,
    item.chave,
    item.tipo,
    item.prioridade,
    Number(
      item.score || 0
    ),
    item.urgencia,
    item.titulo,
    item.mensagem,
    item.evidencia,
    item.acao,
    item.entidade,
    item.entidadeId,
    item.referencia,
    item.dataEvento || '',
    item.diasRestantes ===
      null ||
    item.diasRestantes ===
      undefined
      ? ''
      : Number(
          item.diasRestantes
        ),
    Number(
      item.valor || 0
    ),
    item.status,
    item.primeiraDeteccao || '',
    item.ultimaDeteccao || '',
    item.ultimaResolucao || '',
    item.reabertoEm || '',
    Number(
      item.ocorrencias || 1
    ),
    item.atualizadoEm || ''
  ];
}

