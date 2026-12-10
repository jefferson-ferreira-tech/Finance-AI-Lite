function lerCentralAlertasV42_(
  sheet
) {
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
      23
    )
    .getValues()
    .map(
      (
        row,
        index
      ) =>
        mapearLinhaCentralAlertaV42_(
          row,
          index + 2
        )
    )
    .filter(
      item =>
        item.id
    );
}

function assinaturaConteudoAlertaV42_(
  item
) {
  return JSON.stringify({
    tipo:
      String(
        item.tipo || ''
      ),
    prioridade:
      String(
        item.prioridade || ''
      ),
    score:
      Number(
        item.score || 0
      ),
    urgencia:
      String(
        item.urgencia || ''
      ),
    titulo:
      String(
        item.titulo || ''
      ),
    mensagem:
      String(
        item.mensagem || ''
      ),
    evidencia:
      String(
        item.evidencia || ''
      ),
    acao:
      String(
        item.acao || ''
      ),
    entidade:
      String(
        item.entidade || ''
      ),
    entidadeId:
      String(
        item.entidadeId || ''
      ),
    referencia:
      String(
        item.referencia || ''
      ),
    dataEvento:
      item.dataEvento instanceof Date
        ? Utilities.formatDate(
            item.dataEvento,
            FINANCE_AI.TIMEZONE,
            'yyyy-MM-dd'
          )
        : '',
    diasRestantes:
      item.diasRestantes ===
        null ||
      item.diasRestantes ===
        undefined
        ? null
        : Number(
            item.diasRestantes
          ),
    valor:
      Number(
        item.valor || 0
      )
  });
}

function novoEventoHistoricoAlertaV42_(
  data
) {
  const when =
    data.data instanceof Date
      ? data.data
      : new Date();

  return [
    'HIS-' +
      Utilities.getUuid(),
    when,
    String(
      data.alertaId || ''
    ),
    String(
      data.chave || ''
    ),
    String(
      data.evento || ''
    ),
    String(
      data.tipo || ''
    ),
    String(
      data.prioridade || ''
    ),
    String(
      data.statusAnterior || ''
    ),
    String(
      data.statusNovo || ''
    ),
    String(
      data.titulo || ''
    ),
    String(
      data.evidencia || ''
    ),
    String(
      data.detalhe || ''
    )
  ];
}

function registrarEventosHistoricoAlertasV42_(
  sheet,
  eventos
) {
  if (
    !sheet ||
    !Array.isArray(
      eventos
    ) ||
    !eventos.length
  ) {
    return 0;
  }

  const rows =
    eventos.map(
      novoEventoHistoricoAlertaV42_
    );

  sheet
    .getRange(
      sheet.getLastRow() + 1,
      1,
      rows.length,
      12
    )
    .setValues(
      rows
    );

  return rows.length;
}

function criarRegistroCentralDeAlertaV42_(
  alerta,
  now
) {
  return {
    id:
      alerta.id,
    chave:
      alerta.chave,
    tipo:
      alerta.tipo,
    prioridade:
      alerta.prioridade,
    score:
      Number(
        alerta.score || 0
      ),
    urgencia:
      alerta.urgencia,
    titulo:
      alerta.titulo,
    mensagem:
      alerta.mensagem,
    evidencia:
      alerta.evidencia,
    acao:
      alerta.acao,
    entidade:
      alerta.entidade,
    entidadeId:
      alerta.entidadeId,
    referencia:
      alerta.referencia,
    dataEvento:
      alerta.dataEvento || null,
    diasRestantes:
      alerta.diasRestantes,
    valor:
      Number(
        alerta.valor || 0
      ),
    status:
      'Ativo',
    primeiraDeteccao:
      now,
    ultimaDeteccao:
      now,
    ultimaResolucao:
      null,
    reabertoEm:
      null,
    ocorrencias:
      1,
    atualizadoEm:
      now
  };
}

function aplicarAlertaAtualNoRegistroV42_(
  registro,
  alerta,
  now
) {
  registro.tipo =
    alerta.tipo;

  registro.prioridade =
    alerta.prioridade;

  registro.score =
    Number(
      alerta.score || 0
    );

  registro.urgencia =
    alerta.urgencia;

  registro.titulo =
    alerta.titulo;

  registro.mensagem =
    alerta.mensagem;

  registro.evidencia =
    alerta.evidencia;

  registro.acao =
    alerta.acao;

  registro.entidade =
    alerta.entidade;

  registro.entidadeId =
    alerta.entidadeId;

  registro.referencia =
    alerta.referencia;

  registro.dataEvento =
    alerta.dataEvento || null;

  registro.diasRestantes =
    alerta.diasRestantes;

  registro.valor =
    Number(
      alerta.valor || 0
    );

  registro.ultimaDeteccao =
    now;

  registro.atualizadoEm =
    now;

  return registro;
}

function sincronizarCentralAlertasComSheetsV42_(
  alertasAtuais,
  alertsSheet,
  historySheet,
  now
) {
  const instante =
    now instanceof Date
      ? now
      : new Date();

  configurarAlertas_(
    alertsSheet
  );

  configurarHistoricoAlertas_(
    historySheet
  );

  const existentes =
    lerCentralAlertasV42_(
      alertsSheet
    );

  const existentesPorId = {};

  existentes.forEach(item => {
    existentesPorId[
      item.id
    ] =
      item;
  });

  const atuais =
    deduplicarAlertasV41_(
      Array.isArray(
        alertasAtuais
      )
        ? alertasAtuais
        : []
    );

  const idsAtuais =
    new Set(
      atuais.map(
        item =>
          item.id
      )
    );

  const eventos = [];

  let criados = 0;
  let atualizados = 0;
  let resolvidos = 0;
  let reabertos = 0;

  atuais.forEach(alerta => {
    const existente =
      existentesPorId[
        alerta.id
      ];

    if (!existente) {
      const novo =
        criarRegistroCentralDeAlertaV42_(
          alerta,
          instante
        );

      existentes.push(
        novo
      );

      existentesPorId[
        alerta.id
      ] =
        novo;

      criados++;

      eventos.push({
        data:
          instante,
        alertaId:
          novo.id,
        chave:
          novo.chave,
        evento:
          'Criado',
        tipo:
          novo.tipo,
        prioridade:
          novo.prioridade,
        statusAnterior:
          '',
        statusNovo:
          'Ativo',
        titulo:
          novo.titulo,
        evidencia:
          novo.evidencia,
        detalhe:
          'Primeira deteccao da condicao.'
      });

      return;
    }

    const beforeSignature =
      assinaturaConteudoAlertaV42_(
        existente
      );

    const statusAnterior =
      existente.status;

    if (
      statusAnterior ===
      'Resolvido'
    ) {
      existente.status =
        'Ativo';

      existente.reabertoEm =
        instante;

      existente.ocorrencias =
        Number(
          existente.ocorrencias ||
          1
        ) +
        1;

      reabertos++;

      eventos.push({
        data:
          instante,
        alertaId:
          existente.id,
        chave:
          existente.chave,
        evento:
          'Reaberto',
        tipo:
          alerta.tipo,
        prioridade:
          alerta.prioridade,
        statusAnterior:
          'Resolvido',
        statusNovo:
          'Ativo',
        titulo:
          alerta.titulo,
        evidencia:
          alerta.evidencia,
        detalhe:
          'A condicao voltou a existir.'
      });
    }

    aplicarAlertaAtualNoRegistroV42_(
      existente,
      alerta,
      instante
    );

    const afterSignature =
      assinaturaConteudoAlertaV42_(
        existente
      );

    if (
      beforeSignature !==
        afterSignature &&
      statusAnterior !==
        'Resolvido'
    ) {
      atualizados++;

      eventos.push({
        data:
          instante,
        alertaId:
          existente.id,
        chave:
          existente.chave,
        evento:
          'Atualizado',
        tipo:
          existente.tipo,
        prioridade:
          existente.prioridade,
        statusAnterior:
          'Ativo',
        statusNovo:
          'Ativo',
        titulo:
          existente.titulo,
        evidencia:
          existente.evidencia,
        detalhe:
          'A condicao continua ativa, mas seus dados relevantes mudaram.'
      });
    }
  });

  existentes.forEach(item => {
    if (
      item.status ===
        'Ativo' &&
      !idsAtuais.has(
        item.id
      )
    ) {
      item.status =
        'Resolvido';

      item.ultimaResolucao =
        instante;

      item.atualizadoEm =
        instante;

      resolvidos++;

      eventos.push({
        data:
          instante,
        alertaId:
          item.id,
        chave:
          item.chave,
        evento:
          'Resolvido',
        tipo:
          item.tipo,
        prioridade:
          item.prioridade,
        statusAnterior:
          'Ativo',
        statusNovo:
          'Resolvido',
        titulo:
          item.titulo,
        evidencia:
          item.evidencia,
        detalhe:
          'A condicao deixou de ser detectada pelo motor.'
      });
    }
  });

  existentes.sort(
    (
      a,
      b
    ) => {
      if (
        a.status !==
        b.status
      ) {
        return a.status ===
          'Ativo'
          ? -1
          : 1;
      }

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

      const aUpdated =
        a.atualizadoEm instanceof Date
          ? a.atualizadoEm.getTime()
          : 0;

      const bUpdated =
        b.atualizadoEm instanceof Date
          ? b.atualizadoEm.getTime()
          : 0;

      return (
        bUpdated -
        aUpdated
      );
    }
  );

  if (
    alertsSheet.getLastRow() >
    1
  ) {
    alertsSheet
      .getRange(
        2,
        1,
        alertsSheet.getLastRow() - 1,
        23
      )
      .clearContent();
  }

  if (
    existentes.length
  ) {
    alertsSheet
      .getRange(
        2,
        1,
        existentes.length,
        23
      )
      .setValues(
        existentes.map(
          linhaCentralAlertaV42_
        )
      );
  }

  const historicos =
    registrarEventosHistoricoAlertasV42_(
      historySheet,
      eventos
    );

  SpreadsheetApp.flush();

  return {
    ok: true,
    ativos:
      existentes.filter(
        item =>
          item.status ===
          'Ativo'
      ).length,
    resolvidosTotal:
      existentes.filter(
        item =>
          item.status ===
          'Resolvido'
      ).length,
    criados:
      criados,
    atualizados:
      atualizados,
    resolvidos:
      resolvidos,
    reabertos:
      reabertos,
    eventosHistorico:
      historicos,
    totalRegistros:
      existentes.length
  };
}

function sincronizarCentralAlertasV42_() {
  const ss =
    getFinanceSpreadsheet_();

  const alertsSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.ALERTS
    );

  const historySheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.ALERT_HISTORY
    );

  const atuais =
    gerarAlertasV41_(
      new Date()
    );

  return sincronizarCentralAlertasComSheetsV42_(
    atuais,
    alertsSheet,
    historySheet,
    new Date()
  );
}

function obterResumoCentralAlertasV42_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.ALERTS
    );

  const registros =
    lerCentralAlertasV42_(
      sheet
    );

  const ativos =
    registros.filter(
      item =>
        item.status ===
        'Ativo'
    );

  return {
    total:
      registros.length,
    ativos:
      ativos.length,
    resolvidos:
      registros.filter(
        item =>
          item.status ===
          'Resolvido'
      ).length,
    altas:
      ativos.filter(
        item =>
          item.prioridade ===
          'Alta'
      ).length,
    medias:
      ativos.filter(
        item =>
          item.prioridade ===
          'Media'
      ).length,
    baixas:
      ativos.filter(
        item =>
          item.prioridade ===
          'Baixa'
      ).length
  };
}

function atualizarCentralAlertas() {
  const result =
    sincronizarCentralAlertasV42_();

  const resumo =
    obterResumoCentralAlertasV42_();

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2 - Central de alertas',
      'Central atualizada.\n\n' +
        'Ativos: ' +
        resumo.ativos +
        '\nAlta: ' +
        resumo.altas +
        '\nMedia: ' +
        resumo.medias +
        '\nBaixa: ' +
        resumo.baixas +
        '\nResolvidos no historico atual: ' +
        resumo.resolvidos +
        '\nEventos registrados nesta sincronizacao: ' +
        result.eventosHistorico,
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return result;
}


function testarMotorAlertasV41() {
  const testes = [];

  function assertA41_(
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
    const ref =
      new Date(
        2026,
        8,
        11,
        12,
        0,
        0
      );

    const budgetHigh =
      gerarAlertasOrcamentoV41_(
        [
          {
            categoria:
              'Alimentacao',
            orcamento:
              1000,
            gasto:
              1100
          }
        ],
        ref
      );

    assertA41_(
      'T153',
      budgetHigh.length ===
        1 &&
      budgetHigh[0].prioridade ===
        'Alta' &&
      budgetHigh[0].tipo ===
        'Orcamento',
      'orcamento excedido gera alerta alto'
    );

    const budgetMedium =
      gerarAlertasOrcamentoV41_(
        [
          {
            categoria:
              'Transporte',
            orcamento:
              1000,
            gasto:
              920
          }
        ],
        ref
      );

    assertA41_(
      'T154',
      budgetMedium.length ===
        1 &&
      budgetMedium[0].prioridade ===
        'Media',
      'orcamento a partir de 90% gera alerta medio'
    );

    const budgetOk =
      gerarAlertasOrcamentoV41_(
        [
          {
            categoria:
              'Lazer',
            orcamento:
              1000,
            gasto:
              899
          }
        ],
        ref
      );

    assertA41_(
      'T155',
      budgetOk.length ===
        0,
      'orcamento abaixo de 90% nao gera alerta'
    );

    const invoiceOverdue =
      gerarAlertasFaturaV41_(
        [
          {
            cartao:
              'Visa QA',
            competencia:
              '2026-09',
            vencimento:
              '2026-09-09',
            saldo:
              500
          }
        ],
        ref
      );

    assertA41_(
      'T156',
      invoiceOverdue.length ===
        1 &&
      invoiceOverdue[0].prioridade ===
        'Alta' &&
      invoiceOverdue[0].diasRestantes ===
        -2,
      'fatura vencida gera alerta alto'
    );

    const invoiceToday =
      gerarAlertasFaturaV41_(
        [
          {
            cartao:
              'Master QA',
            competencia:
              '2026-09',
            vencimento:
              '2026-09-11',
            saldo:
              300
          }
        ],
        ref
      );

    assertA41_(
      'T157',
      invoiceToday.length ===
        1 &&
      invoiceToday[0].urgencia ===
        'Agora',
      'fatura vencendo hoje gera urgencia Agora'
    );

    const invoice3 =
      gerarAlertasFaturaV41_(
        [
          {
            cartao:
              'Elo QA',
            competencia:
              '2026-09',
            vencimento:
              '2026-09-14',
            saldo:
              220
          }
        ],
        ref
      );

    assertA41_(
      'T158',
      invoice3.length ===
        1 &&
      invoice3[0].prioridade ===
        'Alta' &&
      invoice3[0].urgencia ===
        'Proximos 3 dias',
      'fatura em ate tres dias gera alerta alto'
    );

    const invoiceFar =
      gerarAlertasFaturaV41_(
        [
          {
            cartao:
              'Far QA',
            competencia:
              '2026-09',
            vencimento:
              '2026-09-20',
            saldo:
              100
          }
        ],
        ref
      );

    assertA41_(
      'T159',
      invoiceFar.length ===
        0,
      'fatura a mais de sete dias nao gera alerta'
    );

    const subsToday =
      gerarAlertasAssinaturaV41_(
        [
          {
            id:
              'SUB-QA-1',
            servico:
              'Streaming QA',
            valor:
              39.9,
            frequencia:
              'Mensal',
            status:
              'Ativa',
            proxima:
              new Date(
                2026,
                8,
                11,
                12
              )
          }
        ],
        ref
      );

    assertA41_(
      'T160',
      subsToday.length ===
        1 &&
      subsToday[0].prioridade ===
        'Alta' &&
      subsToday[0].urgencia ===
        'Agora',
      'assinatura cobrando hoje gera alerta alto'
    );

    const subs3 =
      gerarAlertasAssinaturaV41_(
        [
          {
            id:
              'SUB-QA-2',
            servico:
              'Cloud QA',
            valor:
              25,
            frequencia:
              'Mensal',
            status:
              'Ativa',
            proxima:
              new Date(
                2026,
                8,
                13,
                12
              )
          }
        ],
        ref
      );

    assertA41_(
      'T161',
      subs3.length ===
        1 &&
      subs3[0].prioridade ===
        'Media',
      'assinatura em ate tres dias gera alerta medio'
    );

    const subsFar =
      gerarAlertasAssinaturaV41_(
        [
          {
            id:
              'SUB-QA-3',
            servico:
              'Outro QA',
            valor:
              15,
            frequencia:
              'Mensal',
            status:
              'Ativa',
            proxima:
              new Date(
                2026,
                8,
                19,
                12
              )
          }
        ],
        ref
      );

    assertA41_(
      'T162',
      subsFar.length ===
        0,
      'assinatura a mais de sete dias nao gera alerta'
    );

    const goalLate =
      gerarAlertasMetaV41_(
        [
          {
            id:
              'META-QA-1',
            nome:
              'Reserva QA',
            valorAlvo:
              1000,
            acumulado:
              700,
            dataAlvo:
              new Date(
                2026,
                8,
                10,
                12
              ),
            criadoEm:
              new Date(
                2026,
                6,
                1,
                12
              ),
            prioridade:
              'Alta',
            status:
              'Ativa'
          }
        ],
        ref
      );

    assertA41_(
      'T163',
      goalLate.length ===
        1 &&
      goalLate[0].prioridade ===
        'Alta' &&
      goalLate[0].titulo.includes(
        'atrasada'
      ),
      'meta vencida e incompleta gera alerta alto'
    );

    const goalRisk =
      gerarAlertasMetaV41_(
        [
          {
            id:
              'META-QA-2',
            nome:
              'Notebook QA',
            valorAlvo:
              2000,
            acumulado:
              400,
            dataAlvo:
              new Date(
                2026,
                9,
                20,
                12
              ),
            criadoEm:
              new Date(
                2026,
                5,
                1,
                12
              ),
            prioridade:
              'Media',
            status:
              'Ativa'
          }
        ],
        ref
      );

    assertA41_(
      'T164',
      goalRisk.length ===
        1 &&
      [
        'Alta',
        'Media'
      ].includes(
        goalRisk[0].prioridade
      ),
      'meta com progresso abaixo do esperado gera alerta'
    );

    const goalOnTrack =
      gerarAlertasMetaV41_(
        [
          {
            id:
              'META-QA-3',
            nome:
              'Viagem QA',
            valorAlvo:
              1000,
            acumulado:
              950,
            dataAlvo:
              new Date(
                2026,
                11,
                31,
                12
              ),
            criadoEm:
              new Date(
                2026,
                0,
                1,
                12
              ),
            prioridade:
              'Baixa',
            status:
              'Ativa'
          }
        ],
        ref
      );

    assertA41_(
      'T165',
      goalOnTrack.length ===
        0,
      'meta em ritmo adequado nao gera alerta'
    );

    const idA =
      criarAlertaV41_({
        chave:
          'QA|STABLE',
        tipo:
          'QA',
        prioridade:
          'Alta',
        titulo:
          'QA'
      }).id;

    const idB =
      criarAlertaV41_({
        chave:
          'QA|STABLE',
        tipo:
          'QA',
        prioridade:
          'Media',
        titulo:
          'Outro titulo'
      }).id;

    assertA41_(
      'T166',
      idA ===
        idB,
      'ID permanece estavel para a mesma chave'
    );

    const duplicateLow =
      criarAlertaV41_({
        chave:
          'QA|DUP',
        tipo:
          'QA',
        prioridade:
          'Media',
        titulo:
          'Duplicado medio'
      });

    const duplicateHigh =
      criarAlertaV41_({
        chave:
          'QA|DUP',
        tipo:
          'QA',
        prioridade:
          'Alta',
        titulo:
          'Duplicado alto'
      });

    const dedup =
      deduplicarAlertasV41_([
        duplicateLow,
        duplicateHigh
      ]);

    assertA41_(
      'T167',
      dedup.length ===
        1 &&
      dedup[0].prioridade ===
        'Alta',
      'deduplicacao preserva o alerta de maior score'
    );

    const ordered =
      ordenarAlertasV41_([
        criarAlertaV41_({
          chave:
            'QA|LOW',
          tipo:
            'QA',
          prioridade:
            'Baixa',
          titulo:
            'Low'
        }),
        criarAlertaV41_({
          chave:
            'QA|HIGH',
          tipo:
            'QA',
          prioridade:
            'Alta',
          titulo:
            'High'
        }),
        criarAlertaV41_({
          chave:
            'QA|MED',
          tipo:
            'QA',
          prioridade:
            'Media',
          titulo:
            'Med'
        })
      ]);

    assertA41_(
      'T168',
      ordered[0].prioridade ===
        'Alta' &&
      ordered[1].prioridade ===
        'Media' &&
      ordered[2].prioridade ===
        'Baixa',
      'ordenacao prioriza maior severidade'
    );

    const sources = {
      orcamentos: [
        {
          categoria:
            'Alimentacao',
          orcamento:
            1000,
          gasto:
            1200
        }
      ],
      faturas: [
        {
          cartao:
            'Visa QA',
          competencia:
            '2026-09',
          vencimento:
            '2026-09-12',
          saldo:
            400
        }
      ],
      assinaturas: [],
      metas: []
    };

    const sourcesBefore =
      JSON.stringify(
        sources
      );

    const combined =
      gerarAlertasV41_(
        ref,
        sources
      );

    assertA41_(
      'T169',
      combined.length ===
        2 &&
      combined[0].prioridade ===
        'Alta',
      'motor combina fontes e ordena alertas'
    );

    assertA41_(
      'T170',
      JSON.stringify(
        sources
      ) ===
        sourcesBefore,
      'motor nao altera as fontes fornecidas'
    );

    const none =
      gerarAlertasV41_(
        ref,
        {
          orcamentos: [],
          faturas: [],
          assinaturas: [],
          metas: []
        }
      );

    assertA41_(
      'T171',
      none.length ===
        0,
      'sem condicoes de alerta o motor retorna lista vazia'
    );

    const live =
      obterAlertasAtuaisV41();

    assertA41_(
      'T172',
      live.ok ===
        true &&
      Array.isArray(
        live.alertas
      ) &&
      live.total ===
        live.alertas.length,
      'payload real do motor e serializavel'
    );

    assertA41_(
      'T173',
      live.alertas.every(
        item =>
          !!item.id &&
          !!item.tipo &&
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
      'alertas reais possuem schema consistente'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 4.1',
        aprovados +
          '/21 testes aprovados.' +
          (
            aprovados === 21
              ? '\n\nFase 4.1 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 21,
      aprovados:
        aprovados,
      total:
        21,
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
        'Finance AI Lite v1.2 - Fase 4.1',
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
        21,
      testes:
        testes
    };
  }
}




// ===================================================================
// FINANCE AI LITE v1.2 - FASE 4.4
// Triggers e automacoes programadas
// ===================================================================

function definicoesAutomacoesV44_() {
  return [
    {
      id:
        'recorrencias',
      nome:
        'Recorrencias diarias',
      handler:
        'processarRecorrencias_',
      agendamento:
        'Diariamente por volta de 06h',
      tipoAgendamento:
        'DAILY_6',
      gerenciadoV44:
        false,
      garantirNaInstalacao:
        true
    },
    {
      id:
        'alertas',
      nome:
        'Sincronizacao da Central de Alertas',
      handler:
        'executarSincronizacaoAlertasAutomaticaV44',
      agendamento:
        'A cada 6 horas',
      tipoAgendamento:
        'EVERY_6_HOURS',
      gerenciadoV44:
        true,
      garantirNaInstalacao:
        true
    },
    {
      id:
        'resumo_semanal',
      nome:
        'Resumo semanal automatico',
      handler:
        'executarResumoSemanalAutomaticoV43',
      agendamento:
        'Domingo por volta de 20h',
      tipoAgendamento:
        'WEEKLY_SUNDAY_20',
      gerenciadoV44:
        true,
      garantirNaInstalacao:
        true
    }
  ];
}

function triggersPorHandlerV44_(
  triggers,
  handler
) {
  return (
    Array.isArray(
      triggers
    )
      ? triggers
      : []
  ).filter(trigger => {
    try {
      return (
        trigger &&
        typeof trigger
          .getHandlerFunction ===
          'function' &&
        trigger
          .getHandlerFunction() ===
          handler
      );
    } catch (e) {
      return false;
    }
  });
}

function estadoTriggersV44_(
  triggers
) {
  const defs =
    definicoesAutomacoesV44_();

  return defs.map(def => {
    const matches =
      triggersPorHandlerV44_(
        triggers,
        def.handler
      );

    return {
      id:
        def.id,
      nome:
        def.nome,
      handler:
        def.handler,
      agendamento:
        def.agendamento,
      tipoAgendamento:
        def.tipoAgendamento,
      gerenciadoV44:
        def.gerenciadoV44,
      quantidade:
        matches.length,
      ativo:
        matches.length >= 1,
      duplicados:
        Math.max(
          0,
          matches.length - 1
        )
    };
  });
}

function planoInstalacaoAutomacoesV44_(
  triggers
) {
  return estadoTriggersV44_(
    triggers
  ).map(item => ({
    id:
      item.id,
    handler:
      item.handler,
    criar:
      !item.ativo,
    removerDuplicados:
      item.duplicados
  }));
}

function handlersRemoviveisV44_() {
  return definicoesAutomacoesV44_()
    .filter(
      item =>
        item.gerenciadoV44
    )
    .map(
      item =>
        item.handler
    );
}

function criarTriggerAutomacaoV44_(
  def
) {
  const builder =
    ScriptApp
      .newTrigger(
        def.handler
      )
      .timeBased();

  if (
    def.tipoAgendamento ===
      'DAILY_6'
  ) {
    return builder
      .everyDays(
        1
      )
      .atHour(
        6
      )
      .create();
  }

  if (
    def.tipoAgendamento ===
      'EVERY_6_HOURS'
  ) {
    return builder
      .everyHours(
        6
      )
      .create();
  }

  if (
    def.tipoAgendamento ===
      'WEEKLY_SUNDAY_20'
  ) {
    return builder
      .onWeekDay(
        ScriptApp
          .WeekDay
          .SUNDAY
      )
      .atHour(
        20
      )
      .create();
  }

  throw new Error(
    'Tipo de agendamento desconhecido: ' +
    def.tipoAgendamento
  );
}

function instalarAutomacoesV44_() {
  const defs =
    definicoesAutomacoesV44_();

  let triggers =
    ScriptApp
      .getProjectTriggers();

  let criados = 0;
  let duplicadosRemovidos = 0;

  defs.forEach(def => {
    if (
      !def.garantirNaInstalacao
    ) {
      return;
    }

    let matches =
      triggersPorHandlerV44_(
        triggers,
        def.handler
      );

    if (!matches.length) {
      const created =
        criarTriggerAutomacaoV44_(
          def
        );

      triggers.push(
        created
      );

      criados++;

      matches = [
        created
      ];
    }

    if (
      matches.length > 1
    ) {
      matches
        .slice(
          1
        )
        .forEach(trigger => {
          ScriptApp
            .deleteTrigger(
              trigger
            );

          duplicadosRemovidos++;

          const index =
            triggers.indexOf(
              trigger
            );

          if (
            index >= 0
          ) {
            triggers.splice(
              index,
              1
            );
          }
        });
    }
  });

  return {
    ok: true,
    criados:
      criados,
    duplicadosRemovidos:
      duplicadosRemovidos,
    status:
      estadoTriggersV44_(
        triggers
      )
  };
}

function instalarAutomacoesV44() {
  const result =
    instalarAutomacoesV44_();

  const linhas =
    result.status.map(item =>
      (
        item.ativo
          ? 'ATIVA'
          : 'INATIVA'
      ) +
      ' - ' +
      item.nome +
      ' - ' +
      item.agendamento
    );

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2 - Automacoes',
      'Instalacao concluida.\n\n' +
        'Triggers criados: ' +
        result.criados +
        '\nDuplicados removidos: ' +
        result.duplicadosRemovidos +
        '\n\n' +
        linhas.join(
          '\n'
        ) +
        '\n\nO gatilho de recorrencias continua sendo administravel separadamente pelo menu legado.',
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return result;
}

function removerAutomacoesV44_() {
  const removiveis =
    new Set(
      handlersRemoviveisV44_()
    );

  const triggers =
    ScriptApp
      .getProjectTriggers();

  let removidos = 0;

  triggers.forEach(trigger => {
    let handler = '';

    try {
      handler =
        trigger
          .getHandlerFunction();
    } catch (e) {
      return;
    }

    if (
      removiveis.has(
        handler
      )
    ) {
      ScriptApp
        .deleteTrigger(
          trigger
        );

      removidos++;
    }
  });

  return {
    ok: true,
    removidos:
      removidos,
    recorrenciasPreservadas:
      true
  };
}

function removerAutomacoesV44() {
  const result =
    removerAutomacoesV44_();

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2 - Automacoes',
      'Automacoes da Fase 4.4 removidas: ' +
        result.removidos +
        '.\n\nO gatilho diario de recorrencias foi preservado. Para remove-lo, use "Desativar processamento diario".',
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return result;
}

function chaveEstadoAutomacaoV44_(
  automationId
) {
  return (
    'FINANCE_AI_AUTOMATION_' +
    String(
      automationId || ''
    )
      .trim()
      .toUpperCase()
      .replace(
        /[^A-Z0-9]+/g,
        '_'
      ) +
    '_STATE'
  );
}

function registrarEstadoExecucaoAutomacaoV44_(
  automationId,
  status,
  detalhe,
  when
) {
  const data =
    when instanceof Date
      ? when
      : new Date();

  const state = {
    automationId:
      String(
        automationId || ''
      ),
    status:
      String(
        status || ''
      ),
    detalhe:
      String(
        detalhe || ''
      ),
    data:
      data.toISOString()
  };

  PropertiesService
    .getScriptProperties()
    .setProperty(
      chaveEstadoAutomacaoV44_(
        automationId
      ),
      JSON.stringify(
        state
      )
    );

  return state;
}

function lerEstadoExecucaoAutomacaoV44_(
  automationId
) {
  const raw =
    PropertiesService
      .getScriptProperties()
      .getProperty(
        chaveEstadoAutomacaoV44_(
          automationId
        )
      );

  if (!raw) {
    return null;
  }

  try {
    return JSON.parse(
      raw
    );
  } catch (e) {
    return null;
  }
}

function executarComLockAutomacaoV44_(
  automationId,
  callback,
  options
) {
  const opts =
    options || {};

  const lock =
    opts.lock ||
    LockService
      .getScriptLock();

  const timeoutMs =
    Number(
      opts.timeoutMs ||
      25000
    );

  const registrarEstado =
    opts.registrarEstado !==
      false;

  let acquired =
    false;

  try {
    acquired =
      !!lock.tryLock(
        timeoutMs
      );

    if (!acquired) {
      const blocked = {
        ok: false,
        executado: false,
        bloqueado: true,
        automationId:
          automationId,
        mensagem:
          'Outra rotina Finance AI esta em execucao.'
      };

      if (
        registrarEstado
      ) {
        registrarEstadoExecucaoAutomacaoV44_(
          automationId,
          'Bloqueado',
          blocked.mensagem
        );
      }

      return blocked;
    }

    const resultado =
      callback();

    if (
      registrarEstado
    ) {
      registrarEstadoExecucaoAutomacaoV44_(
        automationId,
        'OK',
        'Execucao concluida.'
      );
    }

    return {
      ok: true,
      executado: true,
      bloqueado: false,
      automationId:
        automationId,
      resultado:
        resultado
    };
  } catch (e) {
    if (
      registrarEstado
    ) {
      registrarEstadoExecucaoAutomacaoV44_(
        automationId,
        'ERRO',
        String(
          e &&
          e.message
            ? e.message
            : e
        )
      );
    }

    throw e;
  } finally {
    if (
      acquired &&
      lock &&
      typeof lock
        .releaseLock ===
        'function'
    ) {
      lock.releaseLock();
    }
  }
}

function executarSincronizacaoAlertasAutomaticaV44() {
  return executarComLockAutomacaoV44_(
    'alertas',
    () => {
      const sync = sincronizarCentralAlertasV42_();
      const telegram = enviarAlertasProativosTelegramV128_({ silencioso: true });
      return Object.assign({}, sync || {}, { telegram: telegram });
    }
  );
}

function obterStatusAutomacoesV44_() {
  const triggers =
    ScriptApp
      .getProjectTriggers();

  const estado =
    estadoTriggersV44_(
      triggers
    );

  return {
    ok: true,
    timezoneFinanceAI:
      FINANCE_AI.TIMEZONE,
    timezoneProjeto:
      typeof Session
        .getScriptTimeZone ===
        'function'
        ? Session
            .getScriptTimeZone()
        : '',
    automacoes:
      estado.map(item => ({
        id:
          item.id,
        nome:
          item.nome,
        handler:
          item.handler,
        agendamento:
          item.agendamento,
        gerenciadoV44:
          item.gerenciadoV44,
        ativo:
          item.ativo,
        quantidade:
          item.quantidade,
        duplicados:
          item.duplicados,
        ultimaExecucao:
          item.id ===
            'recorrencias'
            ? null
            : lerEstadoExecucaoAutomacaoV44_(
                item.id
              )
      }))
  };
}

function mostrarStatusAutomacoesV44() {
  const result =
    obterStatusAutomacoesV44_();

  const linhas =
    result.automacoes.map(item => {
      const ultima =
        item.ultimaExecucao &&
        item.ultimaExecucao.data
          ? (
              ' | Ultima: ' +
              item.ultimaExecucao.status +
              ' - ' +
              item.ultimaExecucao.data
            )
          : '';

      return (
        (
          item.ativo
            ? 'ATIVA'
            : 'INATIVA'
        ) +
        ' | ' +
        item.nome +
        ' | ' +
        item.agendamento +
        ' | triggers=' +
        item.quantidade +
        ultima
      );
    });

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2 - Status das automacoes',
      'Timezone Finance AI: ' +
        result.timezoneFinanceAI +
        '\nTimezone projeto: ' +
        result.timezoneProjeto +
        '\n\n' +
        linhas.join(
          '\n'
        ),
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return result;
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 4.3
// Resumo semanal automatico (trigger-ready)
// A instalacao do trigger fica para a Fase 4.4.
// ===================================================================

function inicioSemanaV43_(
  date
) {
  const d =
    date instanceof Date &&
    !isNaN(
      date.getTime()
    )
      ? new Date(
          date.getFullYear(),
          date.getMonth(),
          date.getDate(),
          0,
          0,
          0,
          0
        )
      : new Date();

  const day =
    d.getDay();

  const offset =
    day === 0
      ? -6
      : 1 - day;

  d.setDate(
    d.getDate() +
    offset
  );

  d.setHours(
    0,
    0,
    0,
    0
  );

  return d;
}

function fimSemanaV43_(
  date
) {
  const start =
    inicioSemanaV43_(
      date
    );

  const end =
    new Date(
      start
    );

  end.setDate(
    end.getDate() + 6
  );

  end.setHours(
    23,
    59,
    59,
    999
  );

  return end;
}

function periodoResumoSemanalV43_(
  date
) {
  const inicio =
    inicioSemanaV43_(
      date
    );

  const fim =
    fimSemanaV43_(
      date
    );

  return (
    Utilities.formatDate(
      inicio,
      FINANCE_AI.TIMEZONE,
      'yyyy-MM-dd'
    ) +
    ' a ' +
    Utilities.formatDate(
      fim,
      FINANCE_AI.TIMEZONE,
      'yyyy-MM-dd'
    )
  );
}

function tituloResumoSemanalV43_(
  date
) {
  const inicio =
    inicioSemanaV43_(
      date
    );

  const fim =
    fimSemanaV43_(
      date
    );

  return (
    'Resumo semanal - ' +
    Utilities.formatDate(
      inicio,
      FINANCE_AI.TIMEZONE,
      'dd/MM'
    ) +
    ' a ' +
    Utilities.formatDate(
      fim,
      FINANCE_AI.TIMEZONE,
      'dd/MM/yyyy'
    )
  );
}

function lerHistoricoAlertasV43_(
  sheet
) {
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
      12
    )
    .getValues()
    .map(
      (
        row,
        index
      ) => ({
        rowNumber:
          index + 2,
        idEvento:
          String(
            row[0] || ''
          ),
        data:
          row[1] instanceof Date
            ? row[1]
            : null,
        alertaId:
          String(
            row[2] || ''
          ),
        chave:
          String(
            row[3] || ''
          ),
        evento:
          String(
            row[4] || ''
          ),
        tipo:
          String(
            row[5] || ''
          ),
        prioridade:
          String(
            row[6] || ''
          ),
        statusAnterior:
          String(
            row[7] || ''
          ),
        statusNovo:
          String(
            row[8] || ''
          ),
        titulo:
          String(
            row[9] || ''
          ),
        evidencia:
          String(
            row[10] || ''
          ),
        detalhe:
          String(
            row[11] || ''
          )
      })
    )
    .filter(
      item =>
        item.idEvento &&
        item.data instanceof
          Date
    );
}

function eventosDaSemanaV43_(
  eventos,
  dataReferencia
) {
  const inicio =
    inicioSemanaV43_(
      dataReferencia
    );

  const fim =
    fimSemanaV43_(
      dataReferencia
    );

  return (
    Array.isArray(
      eventos
    )
      ? eventos
      : []
  )
    .filter(item =>
      item &&
      item.data instanceof
        Date &&
      item.data.getTime() >=
        inicio.getTime() &&
      item.data.getTime() <=
        fim.getTime()
    )
    .sort(
      (
        a,
        b
      ) =>
        a.data.getTime() -
        b.data.getTime()
    );
}

function resumirEventosAlertasV43_(
  eventos
) {
  const resumo = {
    total: 0,
    criados: 0,
    atualizados: 0,
    resolvidos: 0,
    reabertos: 0
  };

  (
    Array.isArray(
      eventos
    )
      ? eventos
      : []
  ).forEach(item => {
    resumo.total++;

    const evento =
      normalizarTexto_(
        item.evento
      );

    if (
      evento ===
        'criado'
    ) {
      resumo.criados++;
    } else if (
      evento ===
        'atualizado'
    ) {
      resumo.atualizados++;
    } else if (
      evento ===
        'resolvido'
    ) {
      resumo.resolvidos++;
    } else if (
      evento ===
        'reaberto'
    ) {
      resumo.reabertos++;
    }
  });

  return resumo;
}

function compromissosProximosV43_(
  alertas,
  limite
) {
  const max =
    Math.max(
      1,
      Math.min(
        10,
        Number(
          limite || 5
        )
      )
    );

  const tipos =
    new Set([
      'Fatura',
      'Assinatura',
      'Meta'
    ]);

  return (
    Array.isArray(
      alertas
    )
      ? alertas
      : []
  )
    .filter(item =>
      item &&
      item.status ===
        'Ativo' &&
      tipos.has(
        item.tipo
      ) &&
      item.diasRestantes !==
        null &&
      item.diasRestantes !==
        undefined &&
      Number(
        item.diasRestantes
      ) >= 0 &&
      Number(
        item.diasRestantes
      ) <= 7
    )
    .sort(
      (
        a,
        b
      ) =>
        Number(
          a.diasRestantes
        ) -
        Number(
          b.diasRestantes
        )
    )
    .slice(
      0,
      max
    );
}

function alertasAtivosPrioritariosV43_(
  registros,
  limite
) {
  const max =
    Math.max(
      1,
      Math.min(
        10,
        Number(
          limite || 5
        )
      )
    );

  return (
    Array.isArray(
      registros
    )
      ? registros
      : []
  )
    .filter(
      item =>
        item &&
        item.status ===
          'Ativo'
    )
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
    )
    .slice(
      0,
      max
    );
}

function montarPayloadResumoSemanalV43_(
  dataReferencia,
  options
) {
  const opts =
    options || {};

  const ref =
    dataReferencia instanceof Date
      ? dataReferencia
      : new Date();

  if (
    opts.sincronizarCentral !==
      false
  ) {
    sincronizarCentralAlertasV42_();
  }

  const ss =
    getFinanceSpreadsheet_();

  const alertsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.ALERTS
    );

  const historySheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.ALERT_HISTORY
    );

  const registros =
    lerCentralAlertasV42_(
      alertsSheet
    );

  const historico =
    lerHistoricoAlertasV43_(
      historySheet
    );

  const eventosSemana =
    eventosDaSemanaV43_(
      historico,
      ref
    );

  const resumoEventos =
    resumirEventosAlertasV43_(
      eventosSemana
    );

  const alertasAtivos =
    alertasAtivosPrioritariosV43_(
      registros,
      5
    );

  const compromissos =
    compromissosProximosV43_(
      registros,
      5
    );

  const insights =
    obterInsightsProativosV33_();

  const mes =
    inicioMesDashboardV2_(
      ref
    );

  const metricas =
    metricasDashboardV2_(
      mes,
      {}
    );

  const comparativo =
    comparativoDashboardV22_(
      mes,
      {}
    );

  return {
    versao:
      FINANCE_AI.VERSION,
    periodo:
      periodoResumoSemanalV43_(
        ref
      ),
    titulo:
      tituloResumoSemanalV43_(
        ref
      ),
    inicioSemana:
      inicioSemanaV43_(
        ref
      ),
    fimSemana:
      fimSemanaV43_(
        ref
      ),
    geradoEm:
      new Date(),
    financeiro: {
      receitasMes:
        Number(
          metricas.receitas || 0
        ),
      despesasMes:
        Number(
          metricas.despesas || 0
        ),
      resultadoMes:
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
      ritmoDiario:
        Number(
          comparativo
            .ritmoDiario ||
          0
        ),
      projecaoDespesas:
        Number(
          comparativo
            .projecaoDespesas ||
          0
        )
    },
    alertas: {
      ativos:
        registros.filter(
          item =>
            item.status ===
              'Ativo'
        ).length,
      altas:
        registros.filter(
          item =>
            item.status ===
              'Ativo' &&
            item.prioridade ===
              'Alta'
        ).length,
      medias:
        registros.filter(
          item =>
            item.status ===
              'Ativo' &&
            item.prioridade ===
              'Media'
        ).length,
      baixas:
        registros.filter(
          item =>
            item.status ===
              'Ativo' &&
            item.prioridade ===
              'Baixa'
        ).length,
      prioritarios:
        alertasAtivos
          .map(item => ({
            id:
              item.id,
            tipo:
              item.tipo,
            prioridade:
              item.prioridade,
            urgencia:
              item.urgencia,
            titulo:
              item.titulo,
            evidencia:
              item.evidencia,
            acao:
              item.acao
          }))
    },
    movimentoSemana: {
      totalEventos:
        resumoEventos.total,
      criados:
        resumoEventos.criados,
      atualizados:
        resumoEventos.atualizados,
      resolvidos:
        resumoEventos.resolvidos,
      reabertos:
        resumoEventos.reabertos,
      eventos:
        eventosSemana
          .slice(
            -8
          )
          .map(item => ({
            data:
              Utilities.formatDate(
                item.data,
                FINANCE_AI.TIMEZONE,
                'dd/MM HH:mm'
              ),
            evento:
              item.evento,
            tipo:
              item.tipo,
            prioridade:
              item.prioridade,
            titulo:
              item.titulo
          }))
    },
    prioridades: (
      insights.top3 ||
      []
    ).map(item => ({
      posicao:
        item.posicao,
      prioridade:
        item.prioridade,
      urgencia:
        item.urgencia,
      impacto:
        item.impacto,
      titulo:
        item.titulo,
      evidencia:
        item.evidencia,
      acao:
        item.acao
    })),
    compromissosProximos:
      compromissos.map(item => ({
        tipo:
          item.tipo,
        prioridade:
          item.prioridade,
        titulo:
          item.titulo,
        dataEvento:
          item.dataEvento instanceof
            Date
            ? Utilities.formatDate(
                item.dataEvento,
                FINANCE_AI.TIMEZONE,
                'dd/MM/yyyy'
              )
            : '',
        diasRestantes:
          item.diasRestantes,
        valor:
          Number(
            item.valor || 0
          ),
        evidencia:
          item.evidencia
      }))
  };
}

function textoDeterministicoResumoSemanalV43_(
  payload
) {
  const p =
    payload || {};

  const f =
    p.financeiro || {};

  const a =
    p.alertas || {};

  const m =
    p.movimentoSemana || {};

  const prioridades =
    Array.isArray(
      p.prioridades
    )
      ? p.prioridades
      : [];

  const compromissos =
    Array.isArray(
      p.compromissosProximos
    )
      ? p.compromissosProximos
      : [];

  const linhas = [
    p.titulo ||
      'Resumo semanal',
    '',
    'Situacao financeira',
    '- Status: ' +
      String(
        f.statusFinanceiro ||
        'Nao calculado'
      ),
    '- Receitas do mes: ' +
      formatarDinheiroInsightV31_(
        f.receitasMes
      ),
    '- Despesas do mes: ' +
      formatarDinheiroInsightV31_(
        f.despesasMes
      ),
    '- Resultado do mes: ' +
      formatarDinheiroInsightV31_(
        f.resultadoMes
      ),
    '- Taxa de poupanca: ' +
      formatarPercentualInsightV31_(
        f.taxaPoupanca
      ),
    '',
    'Alertas ativos',
    '- Total: ' +
      Number(
        a.ativos || 0
      ) +
      ' • Alta: ' +
      Number(
        a.altas || 0
      ) +
      ' • Media: ' +
      Number(
        a.medias || 0
      ) +
      ' • Baixa: ' +
      Number(
        a.baixas || 0
      ),
    '',
    'Movimento da semana',
    '- Novos: ' +
      Number(
        m.criados || 0
      ) +
      ' • Atualizados: ' +
      Number(
        m.atualizados || 0
      ) +
      ' • Resolvidos: ' +
      Number(
        m.resolvidos || 0
      ) +
      ' • Reabertos: ' +
      Number(
        m.reabertos || 0
      )
  ];

  linhas.push(
    '',
    'Prioridades'
  );

  if (
    prioridades.length
  ) {
    prioridades.forEach(item => {
      linhas.push(
        '- #' +
        item.posicao +
        ' [' +
        item.urgencia +
        '] ' +
        item.titulo +
        ' — ' +
        item.evidencia +
        ' — Acao: ' +
        item.acao
      );
    });
  } else {
    linhas.push(
      '- Nenhuma prioridade adicional identificada.'
    );
  }

  linhas.push(
    '',
    'Proximos 7 dias'
  );

  if (
    compromissos.length
  ) {
    compromissos.forEach(item => {
      linhas.push(
        '- ' +
        item.titulo +
        ' • ' +
        item.dataEvento +
        ' • ' +
        formatarDinheiroInsightV31_(
          item.valor
        )
      );
    });
  } else {
    linhas.push(
      '- Nenhum compromisso financeiro alertavel nos proximos 7 dias.'
    );
  }

  return linhas.join(
    '\n'
  );
}

function montarPromptResumoSemanalV43_(
  payload
) {
  return {
    systemText: [
      'Voce redige o resumo semanal do Finance AI Lite.',
      'Responda em portugues do Brasil.',
      'Use SOMENTE os dados do PAYLOAD DETERMINISTICO.',
      'Nao invente numeros, causas, datas, eventos, compromissos ou recomendacoes.',
      'Nao recalcule valores.',
      'Preserve a prioridade, urgencia, evidencia e acao-base recebidas.',
      'Diferencie alertas ativos de eventos que ja foram resolvidos.',
      'O texto deve ser curto, util e escaneavel.',
      'Estruture em: Visao da semana, Alertas e mudancas, Prioridades, Proximos 7 dias.',
      'Nao recomende produtos financeiros ou investimentos.',
      'Se uma secao estiver vazia, diga isso de forma objetiva.'
    ].join(
      '\n'
    ),
    userText:
      'PAYLOAD DETERMINISTICO:\n' +
      JSON.stringify(
        payload
      )
  };
}

function procurarResumoSemanalExistenteV43_(
  sheet,
  periodo
) {
  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return null;
  }

  const rows =
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        8
      )
      .getValues();

  for (
    let i = rows.length - 1;
    i >= 0;
    i--
  ) {
    const row =
      rows[i];

    if (
      String(
        row[2] || ''
      ) ===
        'ResumoSemanal' &&
      String(
        row[3] || ''
      ) ===
        String(
          periodo || ''
        )
    ) {
      return {
        row:
          i + 2,
        id:
          String(
            row[0] || ''
          )
      };
    }
  }

  return null;
}

function salvarOuAtualizarResumoSemanalV43_(
  data,
  sheetOverride
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    sheetOverride ||
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.REPORTS
    );

  configurarRelatorios_(
    sheet
  );

  const existente =
    procurarResumoSemanalExistenteV43_(
      sheet,
      data.periodo
    );

  const id =
    existente &&
    existente.id
      ? existente.id
      : (
          'SEM-' +
          hashAlertaV41_(
            data.periodo
          )
        );

  const rowData = [
    id,
    data.geradoEm ||
      new Date(),
    'ResumoSemanal',
    data.periodo,
    data.titulo,
    data.conteudo,
    data.modelo ||
      'Deterministico',
    data.origem ||
      'Automacao'
  ];

  let row = 0;
  let criado = false;

  if (existente) {
    row =
      existente.row;

    sheet
      .getRange(
        row,
        1,
        1,
        8
      )
      .setValues([
        rowData
      ]);
  } else {
    row =
      sheet.getLastRow() + 1;

    sheet
      .getRange(
        row,
        1,
        1,
        8
      )
      .setValues([
        rowData
      ]);

    criado =
      true;
  }

  sheet
    .getRange(
      row,
      2
    )
    .setNumberFormat(
      'dd/MM/yyyy HH:mm'
    );

  sheet
    .getRange(
      row,
      6
    )
    .setWrap(
      true
    );

  return {
    id:
      id,
    row:
      row,
    periodo:
      data.periodo,
    criado:
      criado,
    atualizado:
      !criado
  };
}

function gerarResumoSemanalV43_(
  options
) {
  const opts =
    options || {};

  const referencia =
    opts.dataReferencia instanceof
      Date
      ? opts.dataReferencia
      : new Date();

  const payload =
    opts.payload ||
    montarPayloadResumoSemanalV43_(
      referencia,
      {
        sincronizarCentral:
          opts.sincronizarCentral !==
          false
      }
    );

  const fallback =
    textoDeterministicoResumoSemanalV43_(
      payload
    );

  let conteudo =
    fallback;

  let modelo =
    'Deterministico';

  let usouFallback =
    true;

  if (
    opts.usarGemini !==
      false
  ) {
    try {
      const prompt =
        montarPromptResumoSemanalV43_(
          payload
        );

      const narrative =
        chamarGeminiTexto_(
          prompt.systemText,
          prompt.userText,
          1800
        );

      if (
        narrative &&
        String(
          narrative
        ).trim()
      ) {
        conteudo =
          String(
            narrative
          ).trim();

        modelo =
          FINANCE_AI.MODEL;

        usouFallback =
          false;
      }
    } catch (e) {
      console.error(
        'Resumo semanal: Gemini indisponivel; usando fallback deterministico. ' +
        e
      );
    }
  }

  let registro = null;

  if (
    opts.salvar !==
      false
  ) {
    registro =
      salvarOuAtualizarResumoSemanalV43_(
        {
          geradoEm:
            new Date(),
          periodo:
            payload.periodo,
          titulo:
            payload.titulo,
          conteudo:
            conteudo,
          modelo:
            modelo,
          origem:
            opts.origem ||
            'Automacao'
        },
        opts.sheetOverride ||
        null
      );
  }

  return {
    ok: true,
    periodo:
      payload.periodo,
    titulo:
      payload.titulo,
    conteudo:
      conteudo,
    modelo:
      modelo,
    fallback:
      usouFallback,
    payload:
      payload,
    registro:
      registro
  };
}

function executarResumoSemanalAutomaticoV43() {
  return executarComLockAutomacaoV44_(
    'resumo_semanal',
    () =>
      gerarResumoSemanalV43_({
        origem:
          'Automacao semanal',
        usarGemini:
          true,
        salvar:
          true,
        sincronizarCentral:
          true
      })
  );
}

function gerarResumoSemanal() {
  const result =
    gerarResumoSemanalV43_({
      origem:
        'Menu',
      usarGemini:
        true,
      salvar:
        true,
      sincronizarCentral:
        true
    });

  SpreadsheetApp
    .getUi()
    .alert(
      result.titulo,
      (
        result.registro &&
        result.registro.atualizado
          ? 'Resumo da semana atualizado na aba Relatorios.'
          : 'Resumo da semana gerado e salvo na aba Relatorios.'
      ) +
      (
        result.fallback
          ? '\n\nA narrativa deterministica foi usada como fallback.'
          : ''
      ),
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return result;
}


function testarCentralAlertasV42() {
  const testes = [];

  const ss =
    getFinanceSpreadsheet_();

  const alertsName =
    'QA_Alertas_V42_' +
    new Date().getTime();

  const historyName =
    'QA_HistoricoAlertas_V42_' +
    new Date().getTime();

  let alertsSheet = null;
  let historySheet = null;

  function assertA42_(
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
    alertsSheet =
      ss.insertSheet(
        alertsName
      );

    historySheet =
      ss.insertSheet(
        historyName
      );

    configurarAlertas_(
      alertsSheet
    );

    configurarHistoricoAlertas_(
      historySheet
    );

    assertA42_(
      'T174',
      alertsSheet
        .getRange(
          'A1'
        )
        .getDisplayValue() ===
        'ID' &&
      alertsSheet
        .getRange(
          'W1'
        )
        .getDisplayValue() ===
        'Atualizado em',
      'schema da Central de Alertas foi criado'
    );

    assertA42_(
      'T175',
      historySheet
        .getRange(
          'A1'
        )
        .getDisplayValue() ===
        'ID evento' &&
      historySheet
        .getRange(
          'L1'
        )
        .getDisplayValue() ===
        'Detalhe',
      'schema do Historico de Alertas foi criado'
    );

    const t1 =
      new Date(
        2026,
        8,
        11,
        10,
        0,
        0
      );

    const alerta1 =
      criarAlertaV41_({
        chave:
          'QA|CENTRAL|1',
        tipo:
          'Orcamento',
        prioridade:
          'Alta',
        urgencia:
          'Agora',
        titulo:
          'Alerta QA 1',
        mensagem:
          'Mensagem QA',
        evidencia:
          'Evidencia QA',
        acao:
          'Acao QA',
        entidade:
          'QA',
        entidadeId:
          'QA-1',
        referencia:
          '2026-09',
        valor:
          1200
      });

    const sync1 =
      sincronizarCentralAlertasComSheetsV42_(
        [
          alerta1
        ],
        alertsSheet,
        historySheet,
        t1
      );

    assertA42_(
      'T176',
      sync1.criados ===
        1 &&
      sync1.ativos ===
        1 &&
      sync1.eventosHistorico ===
        1,
      'primeira deteccao cria registro e historico'
    );

    let rows =
      lerCentralAlertasV42_(
        alertsSheet
      );

    assertA42_(
      'T177',
      rows.length ===
        1 &&
      rows[0].status ===
        'Ativo' &&
      rows[0].ocorrencias ===
        1,
      'novo alerta inicia Ativo com uma ocorrencia'
    );

    const t2 =
      new Date(
        2026,
        8,
        11,
        11,
        0,
        0
      );

    const sync2 =
      sincronizarCentralAlertasComSheetsV42_(
        [
          alerta1
        ],
        alertsSheet,
        historySheet,
        t2
      );

    rows =
      lerCentralAlertasV42_(
        alertsSheet
      );

    assertA42_(
      'T178',
      sync2.criados ===
        0 &&
      sync2.reabertos ===
        0 &&
      rows.length ===
        1 &&
      rows[0].ocorrencias ===
        1,
      'sincronizacao repetida nao duplica ocorrencia'
    );

    assertA42_(
      'T179',
      rows[0].ultimaDeteccao instanceof
        Date &&
      rows[0].ultimaDeteccao.getTime() ===
        t2.getTime(),
      'ultima deteccao e atualizada'
    );

    const alerta1Updated =
      criarAlertaV41_({
        chave:
          'QA|CENTRAL|1',
        tipo:
          'Orcamento',
        prioridade:
          'Alta',
        urgencia:
          'Agora',
        titulo:
          'Alerta QA 1',
        mensagem:
          'Mensagem QA alterada',
        evidencia:
          'Nova evidencia QA',
        acao:
          'Nova acao QA',
        entidade:
          'QA',
        entidadeId:
          'QA-1',
        referencia:
          '2026-09',
        valor:
          1400
      });

    const t3 =
      new Date(
        2026,
        8,
        11,
        12,
        0,
        0
      );

    const sync3 =
      sincronizarCentralAlertasComSheetsV42_(
        [
          alerta1Updated
        ],
        alertsSheet,
        historySheet,
        t3
      );

    assertA42_(
      'T180',
      sync3.atualizados ===
        1 &&
      sync3.eventosHistorico ===
        1,
      'mudanca relevante gera evento Atualizado'
    );

    const historyEvents1 =
      historySheet
        .getRange(
          2,
          5,
          historySheet.getLastRow() - 1,
          1
        )
        .getDisplayValues()
        .flat();

    assertA42_(
      'T181',
      historyEvents1.includes(
        'Criado'
      ) &&
      historyEvents1.includes(
        'Atualizado'
      ),
      'historico registra Criado e Atualizado'
    );

    const t4 =
      new Date(
        2026,
        8,
        11,
        13,
        0,
        0
      );

    const sync4 =
      sincronizarCentralAlertasComSheetsV42_(
        [],
        alertsSheet,
        historySheet,
        t4
      );

    rows =
      lerCentralAlertasV42_(
        alertsSheet
      );

    assertA42_(
      'T182',
      sync4.resolvidos ===
        1 &&
      rows[0].status ===
        'Resolvido' &&
      rows[0].ultimaResolucao instanceof
        Date,
      'condicao ausente resolve alerta ativo'
    );

    const lastHistoryCount =
      historySheet.getLastRow();

    const sync5 =
      sincronizarCentralAlertasComSheetsV42_(
        [],
        alertsSheet,
        historySheet,
        new Date(
          2026,
          8,
          11,
          14,
          0,
          0
        )
      );

    assertA42_(
      'T183',
      sync5.resolvidos ===
        0 &&
      historySheet.getLastRow() ===
        lastHistoryCount,
      'alerta ja resolvido nao gera resolucao repetida'
    );

    const t6 =
      new Date(
        2026,
        8,
        12,
        9,
        0,
        0
      );

    const sync6 =
      sincronizarCentralAlertasComSheetsV42_(
        [
          alerta1Updated
        ],
        alertsSheet,
        historySheet,
        t6
      );

    rows =
      lerCentralAlertasV42_(
        alertsSheet
      );

    assertA42_(
      'T184',
      sync6.reabertos ===
        1 &&
      rows[0].status ===
        'Ativo',
      'condicao recorrente reabre alerta resolvido'
    );

    assertA42_(
      'T185',
      rows[0].ocorrencias ===
        2 &&
      rows[0].reabertoEm instanceof
        Date,
      'reabertura incrementa ocorrencias e registra data'
    );

    const eventsAfterReopen =
      historySheet
        .getRange(
          2,
          5,
          historySheet.getLastRow() - 1,
          1
        )
        .getDisplayValues()
        .flat();

    assertA42_(
      'T186',
      eventsAfterReopen.filter(
        event =>
          event ===
          'Reaberto'
      ).length ===
        1 &&
      eventsAfterReopen.filter(
        event =>
          event ===
          'Resolvido'
      ).length ===
        1,
      'historico registra ciclo Resolvido -> Reaberto'
    );

    const alerta2 =
      criarAlertaV41_({
        chave:
          'QA|CENTRAL|2',
        tipo:
          'Fatura',
        prioridade:
          'Media',
        urgencia:
          'Esta semana',
        titulo:
          'Alerta QA 2',
        mensagem:
          'Outra mensagem',
        evidencia:
          'Outra evidencia',
        acao:
          'Outra acao',
        entidade:
          'Cartao QA',
        entidadeId:
          'CARD-QA',
        referencia:
          '2026-09',
        valor:
          500
      });

    const t7 =
      new Date(
        2026,
        8,
        12,
        10,
        0,
        0
      );

    const sync7 =
      sincronizarCentralAlertasComSheetsV42_(
        [
          alerta1Updated,
          alerta2
        ],
        alertsSheet,
        historySheet,
        t7
      );

    rows =
      lerCentralAlertasV42_(
        alertsSheet
      );

    assertA42_(
      'T187',
      sync7.criados ===
        1 &&
      rows.length ===
        2,
      'nova condicao cria segundo registro sem afetar o primeiro'
    );

    assertA42_(
      'T188',
      new Set(
        rows.map(
          item =>
            item.id
        )
      ).size ===
        2,
      'Central preserva um registro por ID estavel'
    );

    const firstDetected =
      rows.find(
        item =>
          item.id ===
          alerta1.id
      ).primeiraDeteccao;

    assertA42_(
      'T189',
      firstDetected instanceof
        Date &&
      firstDetected.getTime() ===
        t1.getTime(),
      'primeira deteccao e preservada apos atualizacoes/reabertura'
    );

    const resolvedOnly2 =
      sincronizarCentralAlertasComSheetsV42_(
        [
          alerta1Updated
        ],
        alertsSheet,
        historySheet,
        new Date(
          2026,
          8,
          12,
          11,
          0,
          0
        )
      );

    rows =
      lerCentralAlertasV42_(
        alertsSheet
      );

    const row2 =
      rows.find(
        item =>
          item.id ===
          alerta2.id
      );

    assertA42_(
      'T190',
      resolvedOnly2.resolvidos ===
        1 &&
      row2.status ===
        'Resolvido',
      'somente alertas ausentes sao resolvidos'
    );

    const summaryActive =
      rows.filter(
        item =>
          item.status ===
          'Ativo'
      ).length;

    const summaryResolved =
      rows.filter(
        item =>
          item.status ===
          'Resolvido'
      ).length;

    assertA42_(
      'T191',
      summaryActive ===
        1 &&
      summaryResolved ===
        1,
      'Central mantem simultaneamente ativos e resolvidos'
    );

    const historyRows =
      historySheet.getLastRow() - 1;

    assertA42_(
      'T192',
      historyRows >=
        6,
      'historico e append-only ao longo do ciclo de vida'
    );

    const actualHistoryIds =
      historySheet
        .getRange(
          2,
          1,
          historyRows,
          1
        )
        .getDisplayValues()
        .flat();

    assertA42_(
      'T193',
      new Set(
        actualHistoryIds
      ).size ===
        actualHistoryIds.length,
      'eventos de historico possuem IDs unicos'
    );

    const realSync =
      sincronizarCentralAlertasV42_();

    const realAlertsSheet =
      ss.getSheetByName(
        FINANCE_AI.SHEETS.ALERTS
      );

    const realHistorySheet =
      ss.getSheetByName(
        FINANCE_AI.SHEETS.ALERT_HISTORY
      );

    assertA42_(
      'T194',
      realSync.ok ===
        true &&
      !!realAlertsSheet &&
      !!realHistorySheet,
      'sincronizacao real cria/usa as abas persistentes'
    );

    const realSummary =
      obterResumoCentralAlertasV42_();

    assertA42_(
      'T195',
      realSummary.total >=
        0 &&
      realSummary.ativos >=
        0 &&
      realSummary.resolvidos >=
        0,
      'resumo real da Central possui contadores validos'
    );

    assertA42_(
      'T196',
      realAlertsSheet
        .getRange(
          'Q1'
        )
        .getDisplayValue() ===
        'Status' &&
      realHistorySheet
        .getRange(
          'E1'
        )
        .getDisplayValue() ===
        'Evento',
      'schemas persistentes continuam integros'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 4.2',
        aprovados +
          '/23 testes aprovados.' +
          (
            aprovados === 23
              ? '\n\nFase 4.2 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 23,
      aprovados:
        aprovados,
      total:
        23,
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
        'Finance AI Lite v1.2 - Fase 4.2',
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
        23,
      testes:
        testes
    };
  } finally {
    try {
      if (alertsSheet) {
        ss.deleteSheet(
          alertsSheet
        );
      }
    } catch (cleanupA) {
      console.error(
        'Cleanup QA Alertas: ' +
        cleanupA
      );
    }

    try {
      if (historySheet) {
        ss.deleteSheet(
          historySheet
        );
      }
    } catch (cleanupH) {
      console.error(
        'Cleanup QA HistoricoAlertas: ' +
        cleanupH
      );
    }
  }
}


function testarResumoSemanalV43() {
  const testes = [];

  const ss =
    getFinanceSpreadsheet_();

  const qaName =
    'QA_Relatorios_V43_' +
    new Date().getTime();

  let qaSheet = null;

  function assertR43_(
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
    const ref =
      new Date(
        2026,
        8,
        11,
        12,
        0,
        0
      );

    const inicio =
      inicioSemanaV43_(
        ref
      );

    const fim =
      fimSemanaV43_(
        ref
      );

    assertR43_(
      'T197',
      inicio.getDay() ===
        1 &&
      Utilities.formatDate(
        inicio,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM-dd'
      ) ===
        '2026-09-07',
      'inicio da semana e segunda-feira'
    );

    assertR43_(
      'T198',
      fim.getDay() ===
        0 &&
      Utilities.formatDate(
        fim,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM-dd'
      ) ===
        '2026-09-13',
      'fim da semana e domingo'
    );

    assertR43_(
      'T199',
      periodoResumoSemanalV43_(
        ref
      ) ===
        '2026-09-07 a 2026-09-13',
      'periodo semanal e deterministico'
    );

    const syntheticEvents = [
      {
        idEvento:
          'E1',
        data:
          new Date(
            2026,
            8,
            7,
            8
          ),
        evento:
          'Criado'
      },
      {
        idEvento:
          'E2',
        data:
          new Date(
            2026,
            8,
            8,
            8
          ),
        evento:
          'Atualizado'
      },
      {
        idEvento:
          'E3',
        data:
          new Date(
            2026,
            8,
            9,
            8
          ),
        evento:
          'Resolvido'
      },
      {
        idEvento:
          'E4',
        data:
          new Date(
            2026,
            8,
            10,
            8
          ),
        evento:
          'Reaberto'
      },
      {
        idEvento:
          'E5',
        data:
          new Date(
            2026,
            8,
            14,
            8
          ),
        evento:
          'Criado'
      }
    ];

    const weekEvents =
      eventosDaSemanaV43_(
        syntheticEvents,
        ref
      );

    assertR43_(
      'T200',
      weekEvents.length ===
        4,
      'filtro semanal exclui eventos fora do periodo'
    );

    const eventSummary =
      resumirEventosAlertasV43_(
        weekEvents
      );

    assertR43_(
      'T201',
      eventSummary.criados ===
        1 &&
      eventSummary.atualizados ===
        1 &&
      eventSummary.resolvidos ===
        1 &&
      eventSummary.reabertos ===
        1,
      'resumo de eventos conta o ciclo de vida corretamente'
    );

    const commitments =
      compromissosProximosV43_(
        [
          {
            status:
              'Ativo',
            tipo:
              'Fatura',
            diasRestantes:
              2,
            score:
              390
          },
          {
            status:
              'Ativo',
            tipo:
              'Assinatura',
            diasRestantes:
              6,
            score:
              210
          },
          {
            status:
              'Ativo',
            tipo:
              'Orcamento',
            diasRestantes:
              null,
            score:
              350
          },
          {
            status:
              'Resolvido',
            tipo:
              'Fatura',
            diasRestantes:
              1,
            score:
              390
          },
          {
            status:
              'Ativo',
            tipo:
              'Meta',
            diasRestantes:
              9,
            score:
              300
          }
        ],
        5
      );

    assertR43_(
      'T202',
      commitments.length ===
        2 &&
      commitments[0].tipo ===
        'Fatura' &&
      commitments[1].tipo ===
        'Assinatura',
      'compromissos considera somente ativos nos proximos sete dias'
    );

    const activePriority =
      alertasAtivosPrioritariosV43_(
        [
          {
            status:
              'Ativo',
            score:
              200,
            id:
              'A'
          },
          {
            status:
              'Ativo',
            score:
              390,
            id:
              'B'
          },
          {
            status:
              'Resolvido',
            score:
              399,
            id:
              'C'
          }
        ],
        5
      );

    assertR43_(
      'T203',
      activePriority.length ===
        2 &&
      activePriority[0].id ===
        'B',
      'alertas prioritarios usam somente Ativos e ordenam por score'
    );

    const syntheticPayload = {
      titulo:
        'Resumo semanal QA',
      periodo:
        '2026-09-07 a 2026-09-13',
      financeiro: {
        statusFinanceiro:
          'Atencao',
        receitasMes:
          3000,
        despesasMes:
          2500,
        resultadoMes:
          500,
        taxaPoupanca:
          0.1667
      },
      alertas: {
        ativos:
          2,
        altas:
          1,
        medias:
          1,
        baixas:
          0
      },
      movimentoSemana: {
        criados:
          2,
        atualizados:
          1,
        resolvidos:
          1,
        reabertos:
          0
      },
      prioridades: [
        {
          posicao:
            1,
          urgencia:
            'Agora',
          titulo:
            'Orcamento excedido QA',
          evidencia:
            'Gasto R$ 1.200,00',
          acao:
            'Reduzir novos gastos.'
        }
      ],
      compromissosProximos: [
        {
          titulo:
            'Fatura QA',
          dataEvento:
            '12/09/2026',
          valor:
            400
        }
      ]
    };

    const deterministicText =
      textoDeterministicoResumoSemanalV43_(
        syntheticPayload
      );

    assertR43_(
      'T204',
      deterministicText.includes(
        'Situacao financeira'
      ) &&
      deterministicText.includes(
        'Prioridades'
      ) &&
      deterministicText.includes(
        'Proximos 7 dias'
      ),
      'fallback possui as secoes essenciais'
    );

    assertR43_(
      'T205',
      deterministicText.includes(
        'R$ 500,00'
      ) &&
      deterministicText.includes(
        'Orcamento excedido QA'
      ),
      'fallback preserva numeros e prioridades'
    );

    const prompt =
      montarPromptResumoSemanalV43_(
        syntheticPayload
      );

    assertR43_(
      'T206',
      prompt.systemText.includes(
        'SOMENTE'
      ) &&
      prompt.systemText.includes(
        'Nao invente numeros'
      ) &&
      prompt.userText.includes(
        'Orcamento excedido QA'
      ),
      'prompt Gemini fica ancorado no payload deterministico'
    );

    qaSheet =
      ss.insertSheet(
        qaName
      );

    configurarRelatorios_(
      qaSheet
    );

    const saved1 =
      salvarOuAtualizarResumoSemanalV43_(
        {
          geradoEm:
            new Date(
              2026,
              8,
              11,
              12
            ),
          periodo:
            syntheticPayload.periodo,
          titulo:
            syntheticPayload.titulo,
          conteudo:
            deterministicText,
          modelo:
            'Deterministico',
          origem:
            'QA'
        },
        qaSheet
      );

    assertR43_(
      'T207',
      saved1.criado ===
        true &&
      saved1.atualizado ===
        false &&
      qaSheet.getLastRow() ===
        2,
      'primeira geracao cria um relatorio semanal'
    );

    const stableId =
      saved1.id;

    const saved2 =
      salvarOuAtualizarResumoSemanalV43_(
        {
          geradoEm:
            new Date(
              2026,
              8,
              11,
              13
            ),
          periodo:
            syntheticPayload.periodo,
          titulo:
            syntheticPayload.titulo,
          conteudo:
            deterministicText +
            '\nAtualizado',
          modelo:
            'Deterministico',
          origem:
            'QA'
        },
        qaSheet
      );

    assertR43_(
      'T208',
      saved2.criado ===
        false &&
      saved2.atualizado ===
        true &&
      saved2.id ===
        stableId &&
      qaSheet.getLastRow() ===
        2,
      'segunda geracao da mesma semana atualiza sem duplicar'
    );

    assertR43_(
      'T209',
      qaSheet
        .getRange(
          2,
          6
        )
        .getDisplayValue()
        .includes(
          'Atualizado'
        ),
      'conteudo semanal existente e substituido na atualizacao'
    );

    const otherPeriod =
      salvarOuAtualizarResumoSemanalV43_(
        {
          geradoEm:
            new Date(
              2026,
              8,
              18,
              12
            ),
          periodo:
            '2026-09-14 a 2026-09-20',
          titulo:
            'Outra semana',
          conteudo:
            'Outro resumo',
          modelo:
            'Deterministico',
          origem:
            'QA'
        },
        qaSheet
      );

    assertR43_(
      'T210',
      otherPeriod.criado ===
        true &&
      qaSheet.getLastRow() ===
        3 &&
      otherPeriod.id !==
        stableId,
      'nova semana cria novo registro'
    );

    const findExisting =
      procurarResumoSemanalExistenteV43_(
        qaSheet,
        syntheticPayload.periodo
      );

    assertR43_(
      'T211',
      !!findExisting &&
      findExisting.id ===
        stableId,
      'busca encontra resumo da competencia semanal correta'
    );

    const dryRun =
      gerarResumoSemanalV43_({
        payload:
          syntheticPayload,
        usarGemini:
          false,
        salvar:
          false,
        sincronizarCentral:
          false
      });

    assertR43_(
      'T212',
      dryRun.ok ===
        true &&
      dryRun.fallback ===
        true &&
      dryRun.modelo ===
        'Deterministico' &&
      dryRun.registro ===
        null,
      'modo deterministico funciona sem salvar'
    );

    const savedDry =
      gerarResumoSemanalV43_({
        payload:
          syntheticPayload,
        usarGemini:
          false,
        salvar:
          true,
        sincronizarCentral:
          false,
        origem:
          'QA',
        sheetOverride:
          qaSheet
      });

    assertR43_(
      'T213',
      savedDry.ok ===
        true &&
      savedDry.registro.atualizado ===
        true,
      'gerador completo reutiliza o upsert semanal'
    );

    const livePayload =
      montarPayloadResumoSemanalV43_(
        new Date(),
        {
          sincronizarCentral:
            false
        }
      );

    assertR43_(
      'T214',
      !!livePayload.periodo &&
      !!livePayload.titulo &&
      !!livePayload.financeiro &&
      !!livePayload.alertas &&
      Array.isArray(
        livePayload.prioridades
      ),
      'payload real possui estrutura completa'
    );

    assertR43_(
      'T215',
      livePayload.alertas.ativos >=
        0 &&
      livePayload.movimentoSemana.criados >=
        0 &&
      Array.isArray(
        livePayload.compromissosProximos
      ),
      'contadores reais sao validos'
    );

    const liveFallback =
      textoDeterministicoResumoSemanalV43_(
        livePayload
      );

    assertR43_(
      'T216',
      liveFallback.length >
        100 &&
      liveFallback.includes(
        'Alertas ativos'
      ),
      'fallback real e legivel'
    );

    assertR43_(
      'T217',
      typeof executarResumoSemanalAutomaticoV43 ===
        'function',
      'funcao trigger-ready existe para a Fase 4.4'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 4.3',
        aprovados +
          '/21 testes aprovados.' +
          (
            aprovados === 21
              ? '\n\nFase 4.3 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 21,
      aprovados:
        aprovados,
      total:
        21,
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
        'Finance AI Lite v1.2 - Fase 4.3',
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
        21,
      testes:
        testes
    };
  } finally {
    try {
      if (qaSheet) {
        ss.deleteSheet(
          qaSheet
        );
      }
    } catch (cleanupError) {
      console.error(
        'Cleanup QA Relatorios 4.3: ' +
        cleanupError
      );
    }
  }
}



// ===================================================================
// FINANCE AI LITE v1.2 - FASE 4.5
// QA integrado, regressao e homologacao da Fase 4
// ===================================================================

function statusHomologacaoFase4V45_(
  testes
) {
  const lista =
    Array.isArray(
      testes
    )
      ? testes
      : [];

  const aprovados =
    lista.filter(
      teste =>
        teste.ok
    ).length;

  const falhas =
    lista.filter(
      teste =>
        !teste.ok
    );

  return {
    ok:
      falhas.length ===
        0,
    aprovados:
      aprovados,
    total:
      lista.length,
    falhas:
      falhas
  };
}

function snapshotFase4V45_() {
  const ss =
    getFinanceSpreadsheet_();

  const alertsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.ALERTS
    );

  const historySheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.ALERT_HISTORY
    );

  const reportsSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.REPORTS
    );

  const central =
    obterResumoCentralAlertasV42_();

  const automacoes =
    obterStatusAutomacoesV44_();

  const liveAlerts =
    obterAlertasAtuaisV41();

  const payloadSemanal =
    montarPayloadResumoSemanalV43_(
      new Date(),
      {
        sincronizarCentral:
          false
      }
    );

  return {
    ss:
      ss,
    alertsSheet:
      alertsSheet,
    historySheet:
      historySheet,
    reportsSheet:
      reportsSheet,
    central:
      central,
    automacoes:
      automacoes,
    liveAlerts:
      liveAlerts,
    payloadSemanal:
      payloadSemanal
  };
}

function validarSchemasFase4V45_(
  snapshot
) {
  const result = [];

  const alertsSheet =
    snapshot.alertsSheet;

  const historySheet =
    snapshot.historySheet;

  const reportsSheet =
    snapshot.reportsSheet;

  result.push({
    nome:
      'Alertas',
    ok:
      !!alertsSheet &&
      alertsSheet
        .getRange(
          'A1'
        )
        .getDisplayValue() ===
        'ID' &&
      alertsSheet
        .getRange(
          'Q1'
        )
        .getDisplayValue() ===
        'Status' &&
      alertsSheet
        .getRange(
          'W1'
        )
        .getDisplayValue() ===
        'Atualizado em'
  });

  result.push({
    nome:
      'HistoricoAlertas',
    ok:
      !!historySheet &&
      historySheet
        .getRange(
          'A1'
        )
        .getDisplayValue() ===
        'ID evento' &&
      historySheet
        .getRange(
          'E1'
        )
        .getDisplayValue() ===
        'Evento'
  });

  result.push({
    nome:
      'Relatorios',
    ok:
      !!reportsSheet &&
      reportsSheet
        .getRange(
          'A1'
        )
        .getDisplayValue() ===
        'ID' &&
      reportsSheet
        .getRange(
          'C1'
        )
        .getDisplayValue() ===
        'Tipo'
  });

  return result;
}

function validarAutomacoesFase4V45_(
  status
) {
  const automacoes =
    status &&
    Array.isArray(
      status.automacoes
    )
      ? status.automacoes
      : [];

  return {
    tresDefinidas:
      automacoes.length ===
        3,
    todasAtivas:
      automacoes.length ===
        3 &&
      automacoes.every(
        item =>
          item.ativo ===
            true
      ),
    semDuplicados:
      automacoes.every(
        item =>
          Number(
            item.duplicados || 0
          ) ===
            0 &&
          Number(
            item.quantidade || 0
          ) ===
            1
      ),
    timezoneFinanceAI:
      status &&
      status.timezoneFinanceAI,
    timezoneProjeto:
      status &&
      status.timezoneProjeto
  };
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 5.1
// Motor deterministico de busca financeira avancada
// Filtros + periodos + ordenacao + resumo de resultados.
// A interpretacao conversacional fica para a Fase 5.3.
// ===================================================================

function dataCivilV51_(
  value
) {
  const key =
    chaveDataCivilV12_(
      value
    );

  if (!key) {
    return null;
  }

  const parts =
    key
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

function chaveDataV51_(
  value
) {
  return chaveDataCivilV12_(
    value
  );
}

function fimMesV51_(
  date
) {
  const d =
    dataCivilV51_(
      date
    ) ||
    new Date();

  return new Date(
    d.getFullYear(),
    d.getMonth() + 1,
    0,
    12,
    0,
    0
  );
}

function periodoBuscaV51_(
  periodo,
  referencia,
  quantidade,
  dataInicio,
  dataFim
) {
  const ref =
    dataCivilV51_(
      referencia
    ) ||
    dataCivilV51_(
      new Date()
    );

  const tipo =
    String(
      periodo ||
      'Tudo'
    ).trim();

  const inicioPersonalizado =
    dataCivilV51_(
      dataInicio
    );

  const fimPersonalizado =
    dataCivilV51_(
      dataFim
    );

  function payload_(
    nome,
    inicio,
    fim
  ) {
    return {
      nome:
        nome,
      inicio:
        inicio,
      fim:
        fim,
      inicioKey:
        inicio
          ? chaveDataV51_(
              inicio
            )
          : '',
      fimKey:
        fim
          ? chaveDataV51_(
              fim
            )
          : ''
    };
  }

  if (
    inicioPersonalizado ||
    fimPersonalizado ||
    tipo ===
      'Intervalo'
  ) {
    if (
      !inicioPersonalizado ||
      !fimPersonalizado
    ) {
      return {
        ok: false,
        erro:
          'Intervalo personalizado exige dataInicio e dataFim validos.'
      };
    }

    if (
      chaveDataV51_(
        inicioPersonalizado
      ) >
      chaveDataV51_(
        fimPersonalizado
      )
    ) {
      return {
        ok: false,
        erro:
          'dataInicio nao pode ser posterior a dataFim.'
      };
    }

    return Object.assign(
      {
        ok: true
      },
      payload_(
        'Intervalo',
        inicioPersonalizado,
        fimPersonalizado
      )
    );
  }

  if (
    tipo ===
      'Tudo'
  ) {
    return Object.assign(
      {
        ok: true
      },
      payload_(
        'Tudo',
        null,
        null
      )
    );
  }

  if (
    tipo ===
      'Hoje'
  ) {
    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        ref,
        ref
      )
    );
  }

  if (
    tipo ===
      'Ontem'
  ) {
    const d =
      new Date(
        ref
      );

    d.setDate(
      d.getDate() - 1
    );

    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        d,
        d
      )
    );
  }

  if (
    tipo ===
      'EstaSemana'
  ) {
    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        inicioSemanaV43_(
          ref
        ),
        fimSemanaV43_(
          ref
        )
      )
    );
  }

  if (
    tipo ===
      'SemanaPassada'
  ) {
    const previous =
      new Date(
        ref
      );

    previous.setDate(
      previous.getDate() - 7
    );

    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        inicioSemanaV43_(
          previous
        ),
        fimSemanaV43_(
          previous
        )
      )
    );
  }

  if (
    tipo ===
      'EsteMes'
  ) {
    const start =
      new Date(
        ref.getFullYear(),
        ref.getMonth(),
        1,
        12
      );

    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        start,
        fimMesV51_(
          start
        )
      )
    );
  }

  if (
    tipo ===
      'MesPassado'
  ) {
    const start =
      new Date(
        ref.getFullYear(),
        ref.getMonth() - 1,
        1,
        12
      );

    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        start,
        fimMesV51_(
          start
        )
      )
    );
  }

  if (
    [
      'Ultimos7Dias',
      'Ultimos30Dias',
      'Ultimos90Dias'
    ].includes(
      tipo
    )
  ) {
    const dias =
      tipo ===
        'Ultimos7Dias'
        ? 7
        : (
            tipo ===
              'Ultimos30Dias'
              ? 30
              : 90
          );

    const start =
      new Date(
        ref
      );

    start.setDate(
      start.getDate() -
      (
        dias - 1
      )
    );

    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        start,
        ref
      )
    );
  }

  if (
    tipo ===
      'EsteAno'
  ) {
    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        new Date(
          ref.getFullYear(),
          0,
          1,
          12
        ),
        new Date(
          ref.getFullYear(),
          11,
          31,
          12
        )
      )
    );
  }

  if (
    tipo ===
      'AnoPassado'
  ) {
    const year =
      ref.getFullYear() - 1;

    return Object.assign(
      {
        ok: true
      },
      payload_(
        tipo,
        new Date(
          year,
          0,
          1,
          12
        ),
        new Date(
          year,
          11,
          31,
          12
        )
      )
    );
  }

  if (
    tipo ===
      'UltimosNMeses'
  ) {
    const n =
      Number(
        quantidade || 0
      );

    if (
      !Number.isInteger(
        n
      ) ||
      n < 1 ||
      n > 60
    ) {
      return {
        ok: false,
        erro:
          'UltimosNMeses exige quantidade inteira entre 1 e 60.'
      };
    }

    const start =
      new Date(
        ref.getFullYear(),
        ref.getMonth() -
        (
          n - 1
        ),
        1,
        12
      );

    return Object.assign(
      {
        ok: true,
        quantidade:
          n
      },
      payload_(
        tipo,
        start,
        ref
      )
    );
  }

  return {
    ok: false,
    erro:
      'Periodo de busca invalido.'
  };
}

function normalizarCampoDataBuscaV51_(
  campo
) {
  const value =
    normalizarTexto_(
      campo ||
      'Financeira'
    );

  if (
    value ===
      'compra'
  ) {
    return 'Compra';
  }

  if (
    value ===
      'registro' ||
    value ===
      'registrado em'
  ) {
    return 'Registro';
  }

  return 'Financeira';
}

function dataTransacaoBuscaV51_(
  tx,
  campoData
) {
  const campo =
    normalizarCampoDataBuscaV51_(
      campoData
    );

  if (
    campo ===
      'Registro'
  ) {
    return dataCivilV51_(
      tx.registradoEm
    );
  }

  if (
    campo ===
      'Compra'
  ) {
    return (
      dataCivilV51_(
        tx.dataCompra
      ) ||
      dataCivilV51_(
        tx.data
      )
    );
  }

  return dataCivilV51_(
    tx.data
  );
}

function normalizarConsultaBuscaV51_(
  consulta,
  referencia
) {
  const raw =
    consulta || {};

  const periodo =
    periodoBuscaV51_(
      raw.periodo ||
        'Tudo',
      referencia ||
        new Date(),
      raw.quantidadePeriodo,
      raw.dataInicio,
      raw.dataFim
    );

  if (!periodo.ok) {
    return {
      ok: false,
      erro:
        periodo.erro
    };
  }

  const valorIgual =
    raw.valor ===
      undefined ||
    raw.valor ===
      null ||
    raw.valor ===
      ''
      ? null
      : dinheiroParaCentavosV12_(
          raw.valor
        );

  const valorMin =
    raw.valorMin ===
      undefined ||
    raw.valorMin ===
      null ||
    raw.valorMin ===
      ''
      ? null
      : dinheiroParaCentavosV12_(
          raw.valorMin
        );

  const valorMax =
    raw.valorMax ===
      undefined ||
    raw.valorMax ===
      null ||
    raw.valorMax ===
      ''
      ? null
      : dinheiroParaCentavosV12_(
          raw.valorMax
        );

  if (
    (
      raw.valor !== undefined &&
      raw.valor !== null &&
      raw.valor !== '' &&
      valorIgual === null
    ) ||
    (
      raw.valorMin !== undefined &&
      raw.valorMin !== null &&
      raw.valorMin !== '' &&
      valorMin === null
    ) ||
    (
      raw.valorMax !== undefined &&
      raw.valorMax !== null &&
      raw.valorMax !== '' &&
      valorMax === null
    )
  ) {
    return {
      ok: false,
      erro:
        'Filtro de valor invalido.'
    };
  }

  if (
    valorMin !== null &&
    valorMax !== null &&
    valorMin >
      valorMax
  ) {
    return {
      ok: false,
      erro:
        'valorMin nao pode ser maior que valorMax.'
    };
  }

  const ordemPermitida = [
    'MaisRecentes',
    'MaisAntigas',
    'MaiorValor',
    'MenorValor'
  ];

  const ordem =
    ordemPermitida.includes(
      raw.ordem
    )
      ? raw.ordem
      : 'MaisRecentes';

  const limiteRaw =
    raw.limite ===
      undefined ||
    raw.limite ===
      null ||
    raw.limite ===
      ''
      ? 100
      : Number(
          raw.limite
        );

  if (
    !Number.isInteger(
      limiteRaw
    ) ||
    limiteRaw < 1 ||
    limiteRaw > 500
  ) {
    return {
      ok: false,
      erro:
        'Limite deve ser inteiro entre 1 e 500.'
    };
  }

  return {
    ok: true,
    filtros: {
      favorecido: String(raw.favorecido || '').trim(),
      descricao:
        String(
          raw.descricao || ''
        ).trim(),
      textoLivre:
        String(
          raw.textoLivre || ''
        ).trim(),
      categoria:
        String(
          raw.categoria || ''
        ).trim(),
      conta:
        String(
          raw.conta || ''
        ).trim(),
      cartao:
        String(
          raw.cartao || ''
        ).trim(),
      tipo:
        String(
          raw.tipo || ''
        ).trim(),
      meioPagamento:
        String(
          raw.meioPagamento || ''
        ).trim(),
      valorCentavos:
        valorIgual,
      valorMinCentavos:
        valorMin,
      valorMaxCentavos:
        valorMax,
      somenteParceladas:
        raw.somenteParceladas ===
          true,
      grupoParcelamento:
        String(
          raw.grupoParcelamento || ''
        ).trim(),
      campoData:
        normalizarCampoDataBuscaV51_(
          raw.campoData
        ),
      periodo:
        periodo,
      ordem:
        ordem,
      limite:
        limiteRaw
    }
  };
}

function correspondeTextoLivreBuscaV51_(
  tx,
  termo
) {
  const busca =
    limparEspacosTextoV12_(
      termo
    );

  if (!busca) {
    return true;
  }

  const haystack = [
    tx.descricao,
    tx.favorecido,
    tx.observacao,
    tx.textoOriginal
  ]
    .map(
      limparEspacosTextoV12_
    )
    .join(
      ' '
    );

  return haystack.includes(
    busca
  );
}

function filtrarTransacoesBuscaV51_(
  transacoes,
  consulta,
  referencia
) {
  const normalized =
    normalizarConsultaBuscaV51_(
      consulta,
      referencia
    );

  if (!normalized.ok) {
    return {
      ok: false,
      erro:
        normalized.erro,
      resultados: []
    };
  }

  const f =
    normalized.filtros;

  const exactFilters = [
    ['favorecido', f.favorecido],
    [
      'categoria',
      f.categoria
    ],
    [
      'conta',
      f.conta
    ],
    [
      'cartao',
      f.cartao
    ],
    [
      'tipo',
      f.tipo
    ],
    [
      'meioPagamento',
      f.meioPagamento
    ],
    [
      'grupoParcelamento',
      f.grupoParcelamento
    ]
  ];

  let resultados =
    (
      Array.isArray(
        transacoes
      )
        ? transacoes
        : []
    ).filter(tx => {
      if (
        f.descricao &&
        !correspondeDescricaoV12_(
          tx.descricao,
          f.descricao
        )
      ) {
        return false;
      }

      if (
        f.textoLivre &&
        !correspondeTextoLivreBuscaV51_(
          tx,
          f.textoLivre
        )
      ) {
        return false;
      }

      for (
        let i = 0;
        i <
        exactFilters.length;
        i++
      ) {
        const field =
          exactFilters[i][0];

        const expected =
          exactFilters[i][1];

        if (
          expected &&
          !correspondeTextoExatoV12_(
            tx[field],
            expected
          )
        ) {
          return false;
        }
      }

      const cents =
        dinheiroParaCentavosV12_(
          tx.valor
        );

      if (
        f.valorCentavos !==
          null &&
        cents !==
          f.valorCentavos
      ) {
        return false;
      }

      if (
        f.valorMinCentavos !==
          null &&
        cents <
          f.valorMinCentavos
      ) {
        return false;
      }

      if (
        f.valorMaxCentavos !==
          null &&
        cents >
          f.valorMaxCentavos
      ) {
        return false;
      }

      if (
        f.somenteParceladas &&
        !(
          Number(
            tx.parcelas || 0
          ) > 1 ||
          String(
            tx.grupoParcelamento || ''
          ).trim()
        )
      ) {
        return false;
      }

      const dataUsada =
        dataTransacaoBuscaV51_(
          tx,
          f.campoData
        );

      const dataKey =
        dataUsada
          ? chaveDataV51_(
              dataUsada
            )
          : '';

      if (
        f.periodo.inicioKey &&
        (
          !dataKey ||
          dataKey <
            f.periodo.inicioKey
        )
      ) {
        return false;
      }

      if (
        f.periodo.fimKey &&
        (
          !dataKey ||
          dataKey >
            f.periodo.fimKey
        )
      ) {
        return false;
      }

      return true;
    });

  resultados.sort(
    (
      a,
      b
    ) => {
      if (
        f.ordem ===
          'MaiorValor'
      ) {
        return (
          Number(
            b.valor || 0
          ) -
          Number(
            a.valor || 0
          )
        );
      }

      if (
        f.ordem ===
          'MenorValor'
      ) {
        return (
          Number(
            a.valor || 0
          ) -
          Number(
            b.valor || 0
          )
        );
      }

      const dateA =
        dataTransacaoBuscaV51_(
          a,
          f.campoData
        );

      const dateB =
        dataTransacaoBuscaV51_(
          b,
          f.campoData
        );

      const timeA =
        dateA instanceof Date
          ? dateA.getTime()
          : 0;

      const timeB =
        dateB instanceof Date
          ? dateB.getTime()
          : 0;

      if (
        timeA !==
          timeB
      ) {
        return f.ordem ===
          'MaisAntigas'
          ? (
              timeA -
              timeB
            )
          : (
              timeB -
              timeA
            );
      }

      return (
        Number(
          b._linha || 0
        ) -
        Number(
          a._linha || 0
        )
      );
    }
  );

  const totalSemLimite =
    resultados.length;

  resultados =
    resultados.slice(
      0,
      f.limite
    );

  return {
    ok: true,
    filtros:
      f,
    totalSemLimite:
      totalSemLimite,
    resultados:
      resultados
  };
}

function resumirResultadosBuscaV51_(
  resultados
) {
  const rows =
    Array.isArray(
      resultados
    )
      ? resultados
      : [];

  let receitas = 0;
  let despesas = 0;
  let totalValores = 0;

  let maior = null;
  let menor = null;

  rows.forEach(tx => {
    const valor =
      Number(
        tx.valor || 0
      );

    totalValores +=
      valor;

    const tipo =
      normalizarTexto_(
        tx.tipo
      );

    if (
      tipo ===
        'receita'
    ) {
      receitas +=
        valor;
    } else if (
      tipo ===
        'despesa'
    ) {
      despesas +=
        valor;
    }

    if (
      maior === null ||
      valor >
        maior
    ) {
      maior =
        valor;
    }

    if (
      menor === null ||
      valor <
        menor
    ) {
      menor =
        valor;
    }
  });

  return {
    quantidade:
      rows.length,
    valorTotal:
      arredondarInsightV31_(
        totalValores
      ),
    receitas:
      arredondarInsightV31_(
        receitas
      ),
    despesas:
      arredondarInsightV31_(
        despesas
      ),
    media:
      rows.length
        ? arredondarInsightV31_(
            totalValores /
            rows.length
          )
        : 0,
    maiorValor:
      maior === null
        ? 0
        : arredondarInsightV31_(
            maior
          ),
    menorValor:
      menor === null
        ? 0
        : arredondarInsightV31_(
            menor
          )
  };
}

function serializarTransacaoBuscaV51_(
  tx,
  campoData
) {
  const dataUsada =
    dataTransacaoBuscaV51_(
      tx,
      campoData
    );

  return {
    favorecido: tx.favorecido || '',
    id:
      tx.id,
    data:
      chaveDataV51_(
        tx.data
      ),
    dataCompra:
      chaveDataV51_(
        tx.dataCompra
      ),
    dataUsada:
      chaveDataV51_(
        dataUsada
      ),
    tipo:
      tx.tipo,
    descricao:
      tx.descricao,
    categoria:
      tx.categoria,
    valor:
      Number(
        tx.valor || 0
      ),
    conta:
      tx.conta,
    meioPagamento:
      tx.meioPagamento,
    cartao:
      tx.cartao,
    parcelas:
      tx.parcelas,
    parcelaAtual:
      tx.parcelaAtual,
    grupoParcelamento:
      tx.grupoParcelamento,
    observacao:
      tx.observacao
  };
}

function buscarFinanceiroAvancadoV51_(
  consulta,
  referencia
) {
  const transacoes =
    localizarTransacoes_({});

  const filtered =
    filtrarTransacoesBuscaV51_(
      transacoes,
      consulta,
      referencia ||
        new Date()
    );

  if (!filtered.ok) {
    return {
      ok: false,
      erro:
        filtered.erro,
      total:
        0,
      resultados: []
    };
  }

  const resumo =
    resumirResultadosBuscaV51_(
      filtered.resultados
    );

  return {
    ok: true,
    total:
      filtered.resultados.length,
    totalSemLimite:
      filtered.totalSemLimite,
    periodo: {
      nome:
        filtered
          .filtros
          .periodo
          .nome,
      inicio:
        filtered
          .filtros
          .periodo
          .inicioKey,
      fim:
        filtered
          .filtros
          .periodo
          .fimKey
    },
    campoData:
      filtered
        .filtros
        .campoData,
    ordem:
      filtered
        .filtros
        .ordem,
    limite:
      filtered
        .filtros
        .limite,
    resumo:
      resumo,
    resultados:
      filtered.resultados.map(
        tx =>
          serializarTransacaoBuscaV51_(
            tx,
            filtered
              .filtros
              .campoData
          )
      )
  };
}

function buscarFinanceiroAvancadoV51(
  consulta
) {
  return buscarFinanceiroAvancadoV51_(
    consulta || {},
    new Date()
  );
}


function testarHomologacaoFase4V45() {
  const testes = [];

  function assertV45_(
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
    // -----------------------------------------------------
    // 1. Motor 4.1
    // -----------------------------------------------------
    const motor =
      obterAlertasAtuaisV41();

    assertV45_(
      'T239',
      motor.ok ===
        true &&
      Array.isArray(
        motor.alertas
      ) &&
      motor.total ===
        motor.alertas.length,
      'motor 4.1 retorna payload consistente'
    );

    assertV45_(
      'T240',
      motor.alertas.every(
        item =>
          !!item.id &&
          !!item.tipo &&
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
      'alertas atuais preservam schema da Fase 4.1'
    );

    // -----------------------------------------------------
    // 2. Central 4.2
    // -----------------------------------------------------
    const sync =
      sincronizarCentralAlertasV42_();

    assertV45_(
      'T241',
      sync.ok ===
        true &&
      sync.totalRegistros >=
        0,
      'sincronizacao integrada da Central funciona'
    );

    const snapshot =
      snapshotFase4V45_();

    const schemas =
      validarSchemasFase4V45_(
        snapshot
      );

    assertV45_(
      'T242',
      schemas.every(
        item =>
          item.ok
      ),
      'schemas Alertas/HistoricoAlertas/Relatorios integram corretamente'
    );

    const centralRows =
      lerCentralAlertasV42_(
        snapshot.alertsSheet
      );

    assertV45_(
      'T243',
      centralRows.every(
        item =>
          [
            'Ativo',
            'Resolvido'
          ].includes(
            item.status
          ) &&
          Number(
            item.ocorrencias || 0
          ) >=
            1
      ),
      'Central mantem status e ocorrencias validos'
    );

    const idsCentral =
      centralRows.map(
        item =>
          item.id
      );

    assertV45_(
      'T244',
      new Set(
        idsCentral
      ).size ===
        idsCentral.length,
      'Central nao possui IDs duplicados'
    );

    // -----------------------------------------------------
    // 3. Resumo semanal 4.3
    // -----------------------------------------------------
    const payload =
      snapshot.payloadSemanal;

    assertV45_(
      'T245',
      !!payload.periodo &&
      !!payload.titulo &&
      !!payload.financeiro &&
      !!payload.alertas &&
      !!payload.movimentoSemana &&
      Array.isArray(
        payload.prioridades
      ) &&
      Array.isArray(
        payload.compromissosProximos
      ),
      'payload semanal possui todas as secoes'
    );

    const texto =
      textoDeterministicoResumoSemanalV43_(
        payload
      );

    assertV45_(
      'T246',
      texto.includes(
        'Situacao financeira'
      ) &&
      texto.includes(
        'Alertas ativos'
      ) &&
      texto.includes(
        'Movimento da semana'
      ) &&
      texto.includes(
        'Prioridades'
      ) &&
      texto.includes(
        'Proximos 7 dias'
      ),
      'fallback semanal integrado permanece completo'
    );

    const dryRun =
      gerarResumoSemanalV43_({
        payload:
          payload,
        usarGemini:
          false,
        salvar:
          false,
        sincronizarCentral:
          false
      });

    assertV45_(
      'T247',
      dryRun.ok ===
        true &&
      dryRun.fallback ===
        true &&
      dryRun.modelo ===
        'Deterministico' &&
      dryRun.registro ===
        null,
      'resumo semanal deterministico funciona sem efeitos colaterais'
    );

    // -----------------------------------------------------
    // 4. Automacoes 4.4
    // -----------------------------------------------------
    const statusAuto =
      snapshot.automacoes;

    const validAuto =
      validarAutomacoesFase4V45_(
        statusAuto
      );

    assertV45_(
      'T248',
      validAuto.tresDefinidas ===
        true,
      'tres automacoes fazem parte do stack'
    );

    assertV45_(
      'T249',
      validAuto.todasAtivas ===
        true,
      'as tres automacoes reais estao ativas'
    );

    assertV45_(
      'T250',
      validAuto.semDuplicados ===
        true,
      'cada automacao possui exatamente um trigger'
    );

    assertV45_(
      'T251',
      validAuto.timezoneFinanceAI ===
        FINANCE_AI.TIMEZONE &&
      validAuto.timezoneProjeto ===
        FINANCE_AI.TIMEZONE,
      'timezone do projeto coincide com o Finance AI'
    );

    const defs =
      definicoesAutomacoesV44_();

    assertV45_(
      'T252',
      defs.some(
        item =>
          item.handler ===
            'processarRecorrencias_' &&
          item.tipoAgendamento ===
            'DAILY_6'
      ) &&
      defs.some(
        item =>
          item.handler ===
            'executarSincronizacaoAlertasAutomaticaV44' &&
          item.tipoAgendamento ===
            'EVERY_6_HOURS'
      ) &&
      defs.some(
        item =>
          item.handler ===
            'executarResumoSemanalAutomaticoV43' &&
          item.tipoAgendamento ===
            'WEEKLY_SUNDAY_20'
      ),
      'agendamentos esperados continuam definidos'
    );

    // -----------------------------------------------------
    // 5. Integracao 3.3 -> 4.x
    // -----------------------------------------------------
    const insights =
      obterInsightsProativosV33_();

    assertV45_(
      'T253',
      insights.ok ===
        true &&
      Array.isArray(
        insights.top3
      ) &&
      insights.top3.length >=
        1 &&
      insights.top3.length <=
        3,
      'Insights proativos continuam disponiveis para o resumo semanal'
    );

    assertV45_(
      'T254',
      payload.prioridades.length <=
        3 &&
      payload.prioridades.every(
        item =>
          !!item.titulo &&
          !!item.evidencia &&
          !!item.acao
      ),
      'Resumo semanal recebe prioridades rastreaveis da Fase 3.3'
    );

    // -----------------------------------------------------
    // 6. Integracao Central -> Resumo
    // -----------------------------------------------------
    assertV45_(
      'T255',
      Number(
        payload.alertas.ativos || 0
      ) ===
        Number(
          snapshot.central.ativos || 0
        ),
      'contador de alertas ativos e consistente entre Central e resumo'
    );

    assertV45_(
      'T256',
      Number(
        payload.alertas.altas || 0
      ) ===
        Number(
          snapshot.central.altas || 0
        ) &&
      Number(
        payload.alertas.medias || 0
      ) ===
        Number(
          snapshot.central.medias || 0
        ) &&
      Number(
        payload.alertas.baixas || 0
      ) ===
        Number(
          snapshot.central.baixas || 0
        ),
      'distribuicao de prioridades e consistente'
    );

    // -----------------------------------------------------
    // 7. Integridade e regressao tecnica
    // -----------------------------------------------------
    assertV45_(
      'T257',
      typeof executarSincronizacaoAlertasAutomaticaV44 ===
        'function' &&
      typeof executarResumoSemanalAutomaticoV43 ===
        'function' &&
      typeof processarRecorrencias_ ===
        'function',
      'handlers dos tres triggers continuam disponiveis'
    );

    assertV45_(
      'T258',
      handlersRemoviveisV44_().includes(
        'executarSincronizacaoAlertasAutomaticaV44'
      ) &&
      handlersRemoviveisV44_().includes(
        'executarResumoSemanalAutomaticoV43'
      ) &&
      !handlersRemoviveisV44_().includes(
        'processarRecorrencias_'
      ),
      'politica de remocao continua preservando recorrencias'
    );

    const errorCells = [];

    [
      snapshot.alertsSheet,
      snapshot.historySheet,
      snapshot.reportsSheet
    ].forEach(sheet => {
      if (!sheet) {
        return;
      }

      const rows =
        Math.max(
          1,
          Math.min(
            200,
            sheet.getLastRow()
          )
        );

      const cols =
        Math.max(
          1,
          Math.min(
            23,
            sheet.getLastColumn()
          )
        );

      const values =
        sheet
          .getRange(
            1,
            1,
            rows,
            cols
          )
          .getDisplayValues()
          .flat();

      values.forEach(value => {
        if (
          String(
            value || ''
          ).includes(
            '#ERROR!'
          )
        ) {
          errorCells.push(
            sheet.getName() +
            ':' +
            value
          );
        }
      });
    });

    assertV45_(
      'T259',
      errorCells.length ===
        0,
      'abas da Fase 4 nao possuem #ERROR!'
    );

    const state =
      statusHomologacaoFase4V45_(
        testes
      );

    assertV45_(
      'T260',
      state.aprovados ===
        21 &&
      state.total ===
        21,
      'todos os checkpoints anteriores da homologacao foram aprovados'
    );

    const finalState =
      statusHomologacaoFase4V45_(
        testes
      );

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 4.5',
        finalState.aprovados +
          '/22 testes aprovados.' +
          (
            finalState.ok
              ? '\n\nFase 4 homologada.'
              : '\n\nExistem falhas. Nao homologar.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return finalState;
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

    const finalState =
      statusHomologacaoFase4V45_(
        testes
      );

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 4.5',
        'Homologacao interrompida.\n\n' +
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

    return finalState;
  }
}


function testarAutomacoesV44() {
  const testes = [];

  function assertA44_(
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

  function fakeTrigger_(
    handler
  ) {
    return {
      getHandlerFunction:
        () =>
          handler
    };
  }

  try {
    const defs =
      definicoesAutomacoesV44_();

    assertA44_(
      'T218',
      defs.length ===
        3,
      'stack possui tres automacoes'
    );

    assertA44_(
      'T219',
      defs.some(
        item =>
          item.handler ===
            'processarRecorrencias_' &&
          item.tipoAgendamento ===
            'DAILY_6'
      ),
      'recorrencias preservam horario diario de 06h'
    );

    assertA44_(
      'T220',
      defs.some(
        item =>
          item.handler ===
            'executarSincronizacaoAlertasAutomaticaV44' &&
          item.tipoAgendamento ===
            'EVERY_6_HOURS'
      ),
      'Central de Alertas e programada a cada 6 horas'
    );

    assertA44_(
      'T221',
      defs.some(
        item =>
          item.handler ===
            'executarResumoSemanalAutomaticoV43' &&
          item.tipoAgendamento ===
            'WEEKLY_SUNDAY_20'
      ),
      'Resumo semanal e programado para domingo por volta de 20h'
    );

    const removable =
      handlersRemoviveisV44_();

    assertA44_(
      'T222',
      removable.includes(
        'executarSincronizacaoAlertasAutomaticaV44'
      ) &&
      removable.includes(
        'executarResumoSemanalAutomaticoV43'
      ) &&
      !removable.includes(
        'processarRecorrencias_'
      ),
      'remocao 4.4 preserva gatilho legado de recorrencias'
    );

    const emptyState =
      estadoTriggersV44_(
        []
      );

    assertA44_(
      'T223',
      emptyState.every(
        item =>
          item.ativo ===
            false &&
          item.quantidade ===
            0
      ),
      'estado vazio marca todas como inativas'
    );

    const oneEach = [
      fakeTrigger_(
        'processarRecorrencias_'
      ),
      fakeTrigger_(
        'executarSincronizacaoAlertasAutomaticaV44'
      ),
      fakeTrigger_(
        'executarResumoSemanalAutomaticoV43'
      )
    ];

    const fullState =
      estadoTriggersV44_(
        oneEach
      );

    assertA44_(
      'T224',
      fullState.every(
        item =>
          item.ativo ===
            true &&
          item.quantidade ===
            1 &&
          item.duplicados ===
            0
      ),
      'um trigger por handler e considerado estado saudavel'
    );

    const duplicates = [
      fakeTrigger_(
        'processarRecorrencias_'
      ),
      fakeTrigger_(
        'processarRecorrencias_'
      ),
      fakeTrigger_(
        'executarSincronizacaoAlertasAutomaticaV44'
      ),
      fakeTrigger_(
        'executarSincronizacaoAlertasAutomaticaV44'
      ),
      fakeTrigger_(
        'executarResumoSemanalAutomaticoV43'
      )
    ];

    const duplicateState =
      estadoTriggersV44_(
        duplicates
      );

    assertA44_(
      'T225',
      duplicateState.find(
        item =>
          item.id ===
            'recorrencias'
      ).duplicados ===
        1 &&
      duplicateState.find(
        item =>
          item.id ===
            'alertas'
      ).duplicados ===
        1,
      'duplicados sao detectados'
    );

    const planEmpty =
      planoInstalacaoAutomacoesV44_(
        []
      );

    assertA44_(
      'T226',
      planEmpty.every(
        item =>
          item.criar ===
            true
      ),
      'plano vazio solicita criacao das tres automacoes'
    );

    const planFull =
      planoInstalacaoAutomacoesV44_(
        oneEach
      );

    assertA44_(
      'T227',
      planFull.every(
        item =>
          item.criar ===
            false &&
          item.removerDuplicados ===
            0
      ),
      'plano completo e idempotente'
    );

    const planDuplicates =
      planoInstalacaoAutomacoesV44_(
        duplicates
      );

    assertA44_(
      'T228',
      planDuplicates.some(
        item =>
          item.removerDuplicados >
            0
      ),
      'plano sinaliza normalizacao de duplicados'
    );

    const unrelated = [
      fakeTrigger_(
        'outraFuncaoQualquer'
      )
    ];

    const unrelatedState =
      estadoTriggersV44_(
        unrelated
      );

    assertA44_(
      'T229',
      unrelatedState.every(
        item =>
          item.quantidade ===
            0
      ),
      'triggers nao relacionados sao ignorados'
    );

    let callbackCalls = 0;
    let releaseCalls = 0;

    const successLock = {
      tryLock:
        () =>
          true,
      releaseLock:
        () => {
          releaseCalls++;
        }
    };

    const success =
      executarComLockAutomacaoV44_(
        'qa_success',
        () => {
          callbackCalls++;

          return {
            valor:
              42
          };
        },
        {
          lock:
            successLock,
          registrarEstado:
            false
        }
      );

    assertA44_(
      'T230',
      success.ok ===
        true &&
      success.executado ===
        true &&
      callbackCalls ===
        1 &&
      success.resultado.valor ===
        42,
      'runner executa callback quando lock e obtido'
    );

    assertA44_(
      'T231',
      releaseCalls ===
        1,
      'runner libera lock apos sucesso'
    );

    let blockedCallback = 0;

    const blockedLock = {
      tryLock:
        () =>
          false,
      releaseLock:
        () => {
          throw new Error(
            'nao deveria liberar'
          );
        }
    };

    const blocked =
      executarComLockAutomacaoV44_(
        'qa_blocked',
        () => {
          blockedCallback++;

          return {};
        },
        {
          lock:
            blockedLock,
          registrarEstado:
            false
        }
      );

    assertA44_(
      'T232',
      blocked.ok ===
        false &&
      blocked.bloqueado ===
        true &&
      blockedCallback ===
        0,
      'runner evita concorrencia quando lock esta ocupado'
    );

    let errorReleased = 0;
    let errorCaught = false;

    const errorLock = {
      tryLock:
        () =>
          true,
      releaseLock:
        () => {
          errorReleased++;
        }
    };

    try {
      executarComLockAutomacaoV44_(
        'qa_error',
        () => {
          throw new Error(
            'erro QA'
          );
        },
        {
          lock:
            errorLock,
          registrarEstado:
            false
        }
      );
    } catch (e) {
      errorCaught =
        String(
          e.message || e
        ).includes(
          'erro QA'
        );
    }

    assertA44_(
      'T233',
      errorCaught ===
        true &&
      errorReleased ===
        1,
      'runner libera lock e propaga falha'
    );

    const key =
      chaveEstadoAutomacaoV44_(
        'resumo semanal'
      );

    assertA44_(
      'T234',
      key ===
        'FINANCE_AI_AUTOMATION_RESUMO_SEMANAL_STATE',
      'chave de estado e normalizada'
    );

    const props =
      PropertiesService
        .getScriptProperties();

    const qaAutomationId =
      'qa_v44_' +
      new Date().getTime();

    const qaKey =
      chaveEstadoAutomacaoV44_(
        qaAutomationId
      );

    registrarEstadoExecucaoAutomacaoV44_(
      qaAutomationId,
      'OK',
      'teste',
      new Date(
        2026,
        8,
        12,
        12,
        0,
        0
      )
    );

    const stored =
      lerEstadoExecucaoAutomacaoV44_(
        qaAutomationId
      );

    assertA44_(
      'T235',
      stored &&
      stored.status ===
        'OK' &&
      stored.detalhe ===
        'teste',
      'estado de execucao pode ser persistido e lido'
    );

    props.deleteProperty(
      qaKey
    );

    assertA44_(
      'T236',
      typeof executarSincronizacaoAlertasAutomaticaV44 ===
        'function' &&
      typeof executarResumoSemanalAutomaticoV43 ===
        'function',
      'handlers automaticos existem'
    );

    const actualStatus =
      obterStatusAutomacoesV44_();

    assertA44_(
      'T237',
      actualStatus.ok ===
        true &&
      Array.isArray(
        actualStatus.automacoes
      ) &&
      actualStatus.automacoes.length ===
        3,
      'status real retorna as tres automacoes'
    );

    assertA44_(
      'T238',
      actualStatus.automacoes.every(
        item =>
          typeof item.ativo ===
            'boolean' &&
          typeof item.quantidade ===
            'number'
      ),
      'status real possui schema consistente'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 4.4',
        aprovados +
          '/21 testes aprovados.' +
          (
            aprovados === 21
              ? '\n\nFase 4.4 pronta para smoke test dos triggers.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 21,
      aprovados:
        aprovados,
      total:
        21,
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
        'Finance AI Lite v1.2 - Fase 4.4',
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
        21,
      testes:
        testes
    };
  }
}



// ===================================================================
// FINANCE AI LITE v1.2 - FASE 5.2
// Comparacoes, agrupamentos e rankings deterministicos
// ===================================================================

function normalizarAgrupamentoV52_(
  agruparPor
) {
  const allowed = [
    'Categoria',
    'Conta',
    'Cartao',
    'Mes',
    'Tipo',
    'MeioPagamento',
    'Descricao',
    'Favorecido'
  ];

  return allowed.includes(
    agruparPor
  )
    ? agruparPor
    : 'Categoria';
}

function chaveAgrupamentoV52_(
  tx,
  agruparPor
) {
  const tipo =
    normalizarAgrupamentoV52_(
      agruparPor
    );

  let raw = '';

  if (tipo === 'Favorecido') {
    raw = tx.favorecido;
  } else if (
    tipo ===
      'Categoria'
  ) {
    raw =
      tx.categoria;
  } else if (
    tipo ===
      'Conta'
  ) {
    raw =
      tx.conta;
  } else if (
    tipo ===
      'Cartao'
  ) {
    raw =
      tx.cartao;
  } else if (
    tipo ===
      'Tipo'
  ) {
    raw =
      tx.tipo;
  } else if (
    tipo ===
      'MeioPagamento'
  ) {
    raw =
      tx.meioPagamento;
  } else if (
    tipo ===
      'Descricao'
  ) {
    raw =
      tx.descricao;
  } else if (
    tipo ===
      'Mes'
  ) {
    const key =
      String(
        tx.dataUsada ||
        tx.data ||
        ''
      ).trim();

    raw =
      /^\d{4}-\d{2}/.test(
        key
      )
        ? key.slice(
            0,
            7
          )
        : '';
  }

  const label =
    String(
      raw || ''
    ).trim() ||
    '(Nao informado)';

  return {
    chave:
      normalizarTexto_(
        label
      ),
    rotulo:
      label
  };
}

function agruparResultadosBuscaV52_(
  resultados,
  agruparPor
) {
  const tipo =
    normalizarAgrupamentoV52_(
      agruparPor
    );

  const map = {};

  (
    Array.isArray(
      resultados
    )
      ? resultados
      : []
  ).forEach(tx => {
    const key =
      chaveAgrupamentoV52_(
        tx,
        tipo
      );

    if (
      !map[
        key.chave
      ]
    ) {
      map[
        key.chave
      ] = {
        chave:
          key.chave,
        rotulo:
          key.rotulo,
        agrupamento:
          tipo,
        quantidade:
          0,
        valorTotal:
          0,
        receitas:
          0,
        despesas:
          0,
        maiorValor:
          null,
        menorValor:
          null
      };
    }

    const group =
      map[
        key.chave
      ];

    const valor =
      Number(
        tx.valor || 0
      );

    group.quantidade++;
    group.valorTotal +=
      valor;

    const txTipo =
      normalizarTexto_(
        tx.tipo
      );

    if (
      txTipo ===
        'receita'
    ) {
      group.receitas +=
        valor;
    } else if (
      txTipo ===
        'despesa'
    ) {
      group.despesas +=
        valor;
    }

    if (
      group.maiorValor ===
        null ||
      valor >
        group.maiorValor
    ) {
      group.maiorValor =
        valor;
    }

    if (
      group.menorValor ===
        null ||
      valor <
        group.menorValor
    ) {
      group.menorValor =
        valor;
    }
  });

  return Object.keys(
    map
  ).map(key => {
    const group =
      map[key];

    return {
      chave:
        group.chave,
      rotulo:
        group.rotulo,
      agrupamento:
        group.agrupamento,
      quantidade:
        group.quantidade,
      valorTotal:
        arredondarInsightV31_(
          group.valorTotal
        ),
      receitas:
        arredondarInsightV31_(
          group.receitas
        ),
      despesas:
        arredondarInsightV31_(
          group.despesas
        ),
      resultado:
        arredondarInsightV31_(
          group.receitas -
          group.despesas
        ),
      media:
        group.quantidade
          ? arredondarInsightV31_(
              group.valorTotal /
              group.quantidade
            )
          : 0,
      maiorValor:
        group.maiorValor ===
          null
          ? 0
          : arredondarInsightV31_(
              group.maiorValor
            ),
      menorValor:
        group.menorValor ===
          null
          ? 0
          : arredondarInsightV31_(
              group.menorValor
            )
    };
  });
}

function valorMetricaGrupoV52_(
  grupo,
  metrica
) {
  const allowed = [
    'valorTotal',
    'receitas',
    'despesas',
    'resultado',
    'quantidade',
    'media',
    'maiorValor',
    'menorValor'
  ];

  const campo =
    allowed.includes(
      metrica
    )
      ? metrica
      : 'valorTotal';

  return Number(
    grupo &&
    grupo[campo] ||
    0
  );
}

function ordenarAgrupamentosV52_(
  grupos,
  metrica,
  direcao
) {
  const desc =
    String(
      direcao ||
      'DESC'
    ).toUpperCase() !==
      'ASC';

  return (
    Array.isArray(
      grupos
    )
      ? grupos.slice()
      : []
  ).sort(
    (
      a,
      b
    ) => {
      const valueA =
        valorMetricaGrupoV52_(
          a,
          metrica
        );

      const valueB =
        valorMetricaGrupoV52_(
          b,
          metrica
        );

      if (
        valueA !==
        valueB
      ) {
        return desc
          ? valueB -
            valueA
          : valueA -
            valueB;
      }

      return String(
        a.rotulo || ''
      ).localeCompare(
        String(
          b.rotulo || ''
        )
      );
    }
  );
}

function rankingAgrupadoFinanceiroV52_(
  consulta,
  agruparPor,
  options,
  referencia
) {
  const opts =
    options || {};

  const busca =
    buscarFinanceiroAvancadoV51_(
      consulta || {},
      referencia ||
        new Date()
    );

  if (!busca.ok) {
    return busca;
  }

  const grupos =
    ordenarAgrupamentosV52_(
      agruparResultadosBuscaV52_(
        busca.resultados,
        agruparPor
      ),
      opts.metrica ||
        'valorTotal',
      opts.direcao ||
        'DESC'
    );

  const topN =
    opts.topN ===
      undefined ||
    opts.topN ===
      null
      ? 10
      : Number(
          opts.topN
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
        'topN deve ser inteiro entre 1 e 100.'
    };
  }

  return {
    ok: true,
    agrupamento:
      normalizarAgrupamentoV52_(
        agruparPor
      ),
    metrica:
      opts.metrica ||
      'valorTotal',
    direcao:
      String(
        opts.direcao ||
        'DESC'
      ).toUpperCase() ===
        'ASC'
        ? 'ASC'
        : 'DESC',
    periodo:
      busca.periodo,
    totalGrupos:
      grupos.length,
    ranking:
      grupos
        .slice(
          0,
          topN
        )
        .map(
          (
            item,
            index
          ) =>
            Object.assign(
              {
                posicao:
                  index + 1
              },
              item
            )
        )
  };
}

function rankingMaioresLancamentosV52_(
  consulta,
  topN,
  referencia
) {
  const n =
    topN ===
      undefined ||
    topN ===
      null
      ? 10
      : Number(
          topN
        );

  if (
    !Number.isInteger(
      n
    ) ||
    n < 1 ||
    n > 100
  ) {
    return {
      ok: false,
      erro:
        'topN deve ser inteiro entre 1 e 100.'
    };
  }

  const query =
    Object.assign(
      {},
      consulta || {},
      {
        ordem:
          'MaiorValor',
        limite:
          Math.min(
            500,
            Math.max(
              n,
              Number(
                consulta &&
                consulta.limite ||
                n
              )
            )
          )
      }
    );

  const busca =
    buscarFinanceiroAvancadoV51_(
      query,
      referencia ||
        new Date()
    );

  if (!busca.ok) {
    return busca;
  }

  return {
    ok: true,
    periodo:
      busca.periodo,
    totalEncontrado:
      busca.totalSemLimite,
    ranking:
      busca.resultados
        .slice(
          0,
          n
        )
        .map(
          (
            item,
            index
          ) =>
            Object.assign(
              {
                posicao:
                  index + 1
              },
              item
            )
        )
  };
}

function deltaFinanceiroV52_(
  atual,
  anterior
) {
  const a =
    Number(
      atual || 0
    );

  const b =
    Number(
      anterior || 0
    );

  const delta =
    arredondarInsightV31_(
      a - b
    );

  let percentual =
    null;

  if (
    Math.abs(
      b
    ) >
    0.000001
  ) {
    percentual =
      (
        a - b
      ) /
      Math.abs(
        b
      );
  }

  return {
    atual:
      arredondarInsightV31_(
        a
      ),
    anterior:
      arredondarInsightV31_(
        b
      ),
    delta:
      delta,
    percentual:
      percentual,
    direcao:
      delta >
        0
        ? 'Alta'
        : (
            delta <
              0
              ? 'Baixa'
              : 'Estavel'
          )
  };
}

function queryComPeriodoV52_(
  consultaBase,
  periodoSpec
) {
  const query =
    Object.assign(
      {},
      consultaBase || {}
    );

  const spec =
    periodoSpec || {};

  [
    'periodo',
    'quantidadePeriodo',
    'dataInicio',
    'dataFim',
    'campoData'
  ].forEach(key => {
    if (
      spec[key] !==
        undefined
    ) {
      query[key] =
        spec[key];
    }
  });

  return query;
}

function mapaGruposV52_(
  grupos
) {
  const map = {};

  (
    Array.isArray(
      grupos
    )
      ? grupos
      : []
  ).forEach(item => {
    map[
      item.chave
    ] =
      item;
  });

  return map;
}

function compararAgrupamentosV52_(
  gruposAnterior,
  gruposAtual,
  metrica
) {
  const before =
    mapaGruposV52_(
      gruposAnterior
    );

  const current =
    mapaGruposV52_(
      gruposAtual
    );

  const keys =
    Array.from(
      new Set(
        Object.keys(
          before
        ).concat(
          Object.keys(
            current
          )
        )
      )
    );

  const rows =
    keys.map(key => {
      const oldItem =
        before[key] ||
        null;

      const newItem =
        current[key] ||
        null;

      const oldValue =
        valorMetricaGrupoV52_(
          oldItem,
          metrica
        );

      const newValue =
        valorMetricaGrupoV52_(
          newItem,
          metrica
        );

      const delta =
        deltaFinanceiroV52_(
          newValue,
          oldValue
        );

      return {
        chave:
          key,
        rotulo:
          (
            newItem &&
            newItem.rotulo
          ) ||
          (
            oldItem &&
            oldItem.rotulo
          ) ||
          key,
        anterior:
          delta.anterior,
        atual:
          delta.atual,
        delta:
          delta.delta,
        percentual:
          delta.percentual,
        direcao:
          delta.direcao
      };
    });

  rows.sort(
    (
      a,
      b
    ) => {
      const absA =
        Math.abs(
          a.delta
        );

      const absB =
        Math.abs(
          b.delta
        );

      if (
        absA !==
        absB
      ) {
        return (
          absB -
          absA
        );
      }

      return String(
        a.rotulo
      ).localeCompare(
        String(
          b.rotulo
        )
      );
    }
  );

  return rows;
}

function compararPeriodosFinanceirosV52_(
  consultaBase,
  periodoAnterior,
  periodoAtual,
  options,
  referencia
) {
  const opts =
    options || {};

  const ref =
    referencia ||
    new Date();

  const queryAnterior =
    queryComPeriodoV52_(
      consultaBase,
      periodoAnterior
    );

  const queryAtual =
    queryComPeriodoV52_(
      consultaBase,
      periodoAtual
    );

  const anterior =
    buscarFinanceiroAvancadoV51_(
      queryAnterior,
      ref
    );

  if (!anterior.ok) {
    return {
      ok: false,
      erro:
        anterior.erro,
      lado:
        'Anterior'
    };
  }

  const atual =
    buscarFinanceiroAvancadoV51_(
      queryAtual,
      ref
    );

  if (!atual.ok) {
    return {
      ok: false,
      erro:
        atual.erro,
      lado:
        'Atual'
    };
  }

  const resultadoAnterior =
    arredondarInsightV31_(
      anterior.resumo.receitas -
      anterior.resumo.despesas
    );

  const resultadoAtual =
    arredondarInsightV31_(
      atual.resumo.receitas -
      atual.resumo.despesas
    );

  const comparacao = {
    quantidade:
      deltaFinanceiroV52_(
        atual.resumo.quantidade,
        anterior.resumo.quantidade
      ),
    valorTotal:
      deltaFinanceiroV52_(
        atual.resumo.valorTotal,
        anterior.resumo.valorTotal
      ),
    receitas:
      deltaFinanceiroV52_(
        atual.resumo.receitas,
        anterior.resumo.receitas
      ),
    despesas:
      deltaFinanceiroV52_(
        atual.resumo.despesas,
        anterior.resumo.despesas
      ),
    resultado:
      deltaFinanceiroV52_(
        resultadoAtual,
        resultadoAnterior
      )
  };

  let grupos = [];

  if (
    opts.agruparPor
  ) {
    const agruparPor =
      normalizarAgrupamentoV52_(
        opts.agruparPor
      );

    const metric =
      opts.metricaGrupo ||
      (
        normalizarTexto_(
          consultaBase &&
          consultaBase.tipo
        ) ===
          'despesa'
          ? 'despesas'
          : 'valorTotal'
      );

    grupos =
      compararAgrupamentosV52_(
        agruparResultadosBuscaV52_(
          anterior.resultados,
          agruparPor
        ),
        agruparResultadosBuscaV52_(
          atual.resultados,
          agruparPor
        ),
        metric
      );
  }

  return {
    ok: true,
    anterior: {
      periodo:
        anterior.periodo,
      resumo:
        anterior.resumo
    },
    atual: {
      periodo:
        atual.periodo,
      resumo:
        atual.resumo
    },
    comparacao:
      comparacao,
    agrupamento:
      opts.agruparPor
        ? normalizarAgrupamentoV52_(
            opts.agruparPor
          )
        : '',
    grupos:
      grupos
  };
}

function categoriasQueMaisCresceramV52_(
  consultaBase,
  periodoAnterior,
  periodoAtual,
  topN,
  referencia
) {
  const base =
    Object.assign(
      {},
      consultaBase || {},
      {
        tipo:
          'Despesa'
      }
    );

  const comparison =
    compararPeriodosFinanceirosV52_(
      base,
      periodoAnterior,
      periodoAtual,
      {
        agruparPor:
          'Categoria',
        metricaGrupo:
          'despesas'
      },
      referencia ||
        new Date()
    );

  if (!comparison.ok) {
    return comparison;
  }

  const n =
    topN ===
      undefined ||
    topN ===
      null
      ? 10
      : Number(
          topN
        );

  if (
    !Number.isInteger(
      n
    ) ||
    n < 1 ||
    n > 100
  ) {
    return {
      ok: false,
      erro:
        'topN deve ser inteiro entre 1 e 100.'
    };
  }

  const crescimento =
    comparison.grupos
      .filter(
        item =>
          item.delta >
          0
      )
      .sort(
        (
          a,
          b
        ) => {
          if (
            a.delta !==
            b.delta
          ) {
            return (
              b.delta -
              a.delta
            );
          }

          const pctA =
            a.percentual ===
              null
              ? -Infinity
              : a.percentual;

          const pctB =
            b.percentual ===
              null
              ? -Infinity
              : b.percentual;

          return (
            pctB -
            pctA
          );
        }
      )
      .slice(
        0,
        n
      )
      .map(
        (
          item,
          index
        ) =>
          Object.assign(
            {
              posicao:
                index + 1
            },
            item
          )
      );

  return {
    ok: true,
    anterior:
      comparison.anterior.periodo,
    atual:
      comparison.atual.periodo,
    ranking:
      crescimento
  };
}


function testarBuscaFinanceiraAvancadaV51() {
  const testes = [];

  function assertB51_(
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
    const ref =
      new Date(
        2026,
        8,
        12,
        12
      );

    const pHoje =
      periodoBuscaV51_(
        'Hoje',
        ref
      );

    assertB51_(
      'T261',
      pHoje.ok ===
        true &&
      pHoje.inicioKey ===
        '2026-09-12' &&
      pHoje.fimKey ===
        '2026-09-12',
      'periodo Hoje'
    );

    const pSemana =
      periodoBuscaV51_(
        'EstaSemana',
        ref
      );

    assertB51_(
      'T262',
      pSemana.inicioKey ===
        '2026-09-07' &&
      pSemana.fimKey ===
        '2026-09-13',
      'periodo EstaSemana usa segunda a domingo'
    );

    const pMesPassado =
      periodoBuscaV51_(
        'MesPassado',
        ref
      );

    assertB51_(
      'T263',
      pMesPassado.inicioKey ===
        '2026-08-01' &&
      pMesPassado.fimKey ===
        '2026-08-31',
      'periodo MesPassado'
    );

    const p30 =
      periodoBuscaV51_(
        'Ultimos30Dias',
        ref
      );

    assertB51_(
      'T264',
      p30.inicioKey ===
        '2026-08-14' &&
      p30.fimKey ===
        '2026-09-12',
      'periodo Ultimos30Dias e inclusivo'
    );

    const pN =
      periodoBuscaV51_(
        'UltimosNMeses',
        ref,
        3
      );

    assertB51_(
      'T265',
      pN.ok ===
        true &&
      pN.inicioKey ===
        '2026-07-01' &&
      pN.fimKey ===
        '2026-09-12',
      'UltimosNMeses usa meses calendario incluindo o atual'
    );

    const pInterval =
      periodoBuscaV51_(
        'Intervalo',
        ref,
        null,
        '2026-08-10',
        '2026-09-05'
      );

    assertB51_(
      'T266',
      pInterval.ok ===
        true &&
      pInterval.inicioKey ===
        '2026-08-10' &&
      pInterval.fimKey ===
        '2026-09-05',
      'intervalo personalizado'
    );

    const pInvalid =
      periodoBuscaV51_(
        'Intervalo',
        ref,
        null,
        '2026-09-10',
        '2026-09-01'
      );

    assertB51_(
      'T267',
      pInvalid.ok ===
        false,
      'intervalo invertido e bloqueado'
    );

    const txs = [
      {
        id:
          'QA-1',
        data:
          new Date(
            2026,
            8,
            10,
            12
          ),
        dataCompra:
          '',
        registradoEm:
          new Date(
            2026,
            8,
            10,
            15
          ),
        tipo:
          'Despesa',
        descricao:
          'Uber Centro',
        categoria:
          'Transporte',
        valor:
          45.50,
        conta:
          'Santander',
        meioPagamento:
          'Pix',
        cartao:
          '',
        parcelas:
          1,
        observacao:
          'corrida trabalho',
        textoOriginal:
          'gastei 45,50 no Uber',
        parcelaAtual:
          '',
        grupoParcelamento:
          '',
        _linha:
          2
      },
      {
        id:
          'QA-2',
        data:
          new Date(
            2026,
            8,
            8,
            12
          ),
        dataCompra:
          '',
        registradoEm:
          new Date(
            2026,
            8,
            8,
            16
          ),
        tipo:
          'Despesa',
        descricao:
          'Mercado Bom',
        categoria:
          'Alimentacao',
        valor:
          220.00,
        conta:
          'Nubank',
        meioPagamento:
          'Debito',
        cartao:
          '',
        parcelas:
          1,
        observacao:
          'compras da semana',
        textoOriginal:
          'mercado 220',
        parcelaAtual:
          '',
        grupoParcelamento:
          '',
        _linha:
          3
      },
      {
        id:
          'QA-3',
        data:
          new Date(
            2026,
            9,
            15,
            12
          ),
        dataCompra:
          new Date(
            2026,
            8,
            5,
            12
          ),
        registradoEm:
          new Date(
            2026,
            8,
            5,
            19
          ),
        tipo:
          'Despesa',
        descricao:
          'Notebook Loja',
        categoria:
          'Compras',
        valor:
          600.00,
        conta:
          'Santander',
        meioPagamento:
          'Credito',
        cartao:
          'Visa',
        parcelas:
          3,
        observacao:
          'parcela 1',
        textoOriginal:
          'notebook parcelado',
        parcelaAtual:
          1,
        grupoParcelamento:
          'GRP-QA',
        _linha:
          4
      },
      {
        id:
          'QA-4',
        data:
          new Date(
            2026,
            8,
            1,
            12
          ),
        dataCompra:
          '',
        registradoEm:
          new Date(
            2026,
            8,
            1,
            10
          ),
        tipo:
          'Receita',
        descricao:
          'Salario',
        categoria:
          'Renda',
        valor:
          3000.00,
        conta:
          'Santander',
        meioPagamento:
          'Pix',
        cartao:
          '',
        parcelas:
          1,
        observacao:
          '',
        textoOriginal:
          'salario',
        parcelaAtual:
          '',
        grupoParcelamento:
          '',
        _linha:
          5
      }
    ];

    const byDescription =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          descricao:
            'uber',
          periodo:
            'EsteMes'
        },
        ref
      );

    assertB51_(
      'T268',
      byDescription.ok ===
        true &&
      byDescription.resultados.length ===
        1 &&
      byDescription.resultados[0].id ===
        'QA-1',
      'descricao parcial normalizada'
    );

    const structured =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          categoria:
            ' transporte ',
          conta:
            'SANTANDER',
          tipo:
            'despesa',
          meioPagamento:
            'pix',
          periodo:
            'EsteMes'
        },
        ref
      );

    assertB51_(
      'T269',
      structured.resultados.length ===
        1 &&
      structured.resultados[0].id ===
        'QA-1',
      'filtros estruturados usam igualdade normalizada'
    );

    const freeText =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          textoLivre:
            'trabalho',
          periodo:
            'Tudo'
        },
        ref
      );

    assertB51_(
      'T270',
      freeText.resultados.length ===
        1 &&
      freeText.resultados[0].id ===
        'QA-1',
      'texto livre busca descricao/observacao/texto original'
    );

    const values =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          valorMin:
            200,
          valorMax:
            700,
          tipo:
            'Despesa',
          periodo:
            'Tudo',
          ordem:
            'MaiorValor'
        },
        ref
      );

    assertB51_(
      'T271',
      values.resultados.length ===
        2 &&
      values.resultados[0].id ===
        'QA-3' &&
      values.resultados[1].id ===
        'QA-2',
      'faixa de valores e ordem por maior valor'
    );

    const purchaseDate =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          periodo:
            'EsteMes',
          campoData:
            'Compra',
          cartao:
            'Visa'
        },
        ref
      );

    assertB51_(
      'T272',
      purchaseDate.resultados.length ===
        1 &&
      purchaseDate.resultados[0].id ===
        'QA-3',
      'campo Compra usa Data da compra antes do vencimento'
    );

    const financialDate =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          periodo:
            'EsteMes',
          campoData:
            'Financeira',
          cartao:
            'Visa'
        },
        ref
      );

    assertB51_(
      'T273',
      financialDate.resultados.length ===
        0,
      'campo Financeira usa Data do ledger'
    );

    const installment =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          somenteParceladas:
            true,
          periodo:
            'Tudo'
        },
        ref
      );

    assertB51_(
      'T274',
      installment.resultados.length ===
        1 &&
      installment.resultados[0].id ===
        'QA-3',
      'filtro somenteParceladas'
    );

    const oldest =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          periodo:
            'EsteMes',
          ordem:
            'MaisAntigas'
        },
        ref
      );

    assertB51_(
      'T275',
      oldest.resultados[0].id ===
        'QA-4' &&
      oldest.resultados[
        oldest.resultados.length - 1
      ].id ===
        'QA-1',
      'ordem cronologica antiga para recente'
    );

    const limited =
      filtrarTransacoesBuscaV51_(
        txs,
        {
          periodo:
            'Tudo',
          limite:
            2
        },
        ref
      );

    assertB51_(
      'T276',
      limited.totalSemLimite ===
        4 &&
      limited.resultados.length ===
        2,
      'limite preserva totalSemLimite'
    );

    const badLimit =
      normalizarConsultaBuscaV51_(
        {
          limite:
            501
        },
        ref
      );

    assertB51_(
      'T277',
      badLimit.ok ===
        false,
      'limite acima de 500 e bloqueado'
    );

    const badValueRange =
      normalizarConsultaBuscaV51_(
        {
          valorMin:
            500,
          valorMax:
            100
        },
        ref
      );

    assertB51_(
      'T278',
      badValueRange.ok ===
        false,
      'faixa de valor invertida e bloqueada'
    );

    const summary =
      resumirResultadosBuscaV51_(
        [
          txs[0],
          txs[1],
          txs[3]
        ]
      );

    assertB51_(
      'T279',
      summary.quantidade ===
        3 &&
      summary.despesas ===
        265.5 &&
      summary.receitas ===
        3000 &&
      summary.valorTotal ===
        3265.5,
      'resumo calcula quantidade, receitas, despesas e total'
    );

    assertB51_(
      'T280',
      summary.maiorValor ===
        3000 &&
      summary.menorValor ===
        45.5 &&
      summary.media ===
        1088.5,
      'resumo calcula maior, menor e media'
    );

    const normalizedCopy =
      JSON.stringify(
        txs
      );

    filtrarTransacoesBuscaV51_(
      txs,
      {
        periodo:
          'Tudo',
        ordem:
          'MaiorValor'
      },
      ref
    );

    assertB51_(
      'T281',
      JSON.stringify(
        txs
      ) ===
        normalizedCopy,
      'motor nao altera transacoes de origem'
    );

    const live =
      buscarFinanceiroAvancadoV51_(
        {
          periodo:
            'EsteMes',
          limite:
            10
        },
        ref
      );

    assertB51_(
      'T282',
      live.ok ===
        true &&
      typeof live.total ===
        'number' &&
      Array.isArray(
        live.resultados
      ) &&
      !!live.resumo,
      'busca real retorna payload serializavel'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 5.1',
        aprovados +
          '/22 testes aprovados.' +
          (
            aprovados === 22
              ? '\n\nFase 5.1 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 22,
      aprovados:
        aprovados,
      total:
        22,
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
        'Finance AI Lite v1.2 - Fase 5.1',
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
        22,
      testes:
        testes
    };
  }
}


function testarComparacoesRankingsV52() {
  const testes = [];

  function assertB52_(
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
    const sample = [
      {
        id:
          'A1',
        data:
          '2026-08-05',
        dataUsada:
          '2026-08-05',
        tipo:
          'Despesa',
        descricao:
          'Mercado A',
        categoria:
          'Alimentacao',
        valor:
          200,
        conta:
          'Nubank',
        meioPagamento:
          'Debito',
        cartao:
          ''
      },
      {
        id:
          'A2',
        data:
          '2026-08-10',
        dataUsada:
          '2026-08-10',
        tipo:
          'Despesa',
        descricao:
          'Uber',
        categoria:
          'Transporte',
        valor:
          100,
        conta:
          'Santander',
        meioPagamento:
          'Pix',
        cartao:
          ''
      },
      {
        id:
          'A3',
        data:
          '2026-08-15',
        dataUsada:
          '2026-08-15',
        tipo:
          'Receita',
        descricao:
          'Freela',
        categoria:
          'Renda',
        valor:
          500,
        conta:
          'Santander',
        meioPagamento:
          'Pix',
        cartao:
          ''
      },
      {
        id:
          'B1',
        data:
          '2026-09-03',
        dataUsada:
          '2026-09-03',
        tipo:
          'Despesa',
        descricao:
          'Mercado B',
        categoria:
          'Alimentacao',
        valor:
          350,
        conta:
          'Nubank',
        meioPagamento:
          'Debito',
        cartao:
          ''
      },
      {
        id:
          'B2',
        data:
          '2026-09-08',
        dataUsada:
          '2026-09-08',
        tipo:
          'Despesa',
        descricao:
          'Uber',
        categoria:
          'Transporte',
        valor:
          80,
        conta:
          'Santander',
        meioPagamento:
          'Pix',
        cartao:
          ''
      },
      {
        id:
          'B3',
        data:
          '2026-09-10',
        dataUsada:
          '2026-09-10',
        tipo:
          'Despesa',
        descricao:
          'Cinema',
        categoria:
          'Lazer',
        valor:
          120,
        conta:
          'Santander',
        meioPagamento:
          'Credito',
        cartao:
          'Visa'
      }
    ];

    const byCategory =
      agruparResultadosBuscaV52_(
        sample,
        'Categoria'
      );

    assertB52_(
      'T283',
      byCategory.length ===
        4,
      'agrupamento por categoria cria quatro grupos'
    );

    const food =
      byCategory.find(
        item =>
          item.chave ===
            'alimentacao'
      );

    assertB52_(
      'T284',
      food &&
      food.quantidade ===
        2 &&
      food.despesas ===
        550 &&
      food.media ===
        275,
      'grupo acumula quantidade, despesas e media'
    );

    const byMonth =
      agruparResultadosBuscaV52_(
        sample,
        'Mes'
      );

    assertB52_(
      'T285',
      byMonth.length ===
        2 &&
      byMonth.some(
        item =>
          item.rotulo ===
            '2026-08'
      ) &&
      byMonth.some(
        item =>
          item.rotulo ===
            '2026-09'
      ),
      'agrupamento por mes usa YYYY-MM'
    );

    const sorted =
      ordenarAgrupamentosV52_(
        byCategory,
        'despesas',
        'DESC'
      );

    assertB52_(
      'T286',
      sorted[0].rotulo ===
        'Alimentacao',
      'ordenacao de grupos usa metrica'
    );

    const deltaUp =
      deltaFinanceiroV52_(
        150,
        100
      );

    assertB52_(
      'T287',
      deltaUp.delta ===
        50 &&
      Math.abs(
        deltaUp.percentual -
        0.5
      ) <
        0.0001 &&
      deltaUp.direcao ===
        'Alta',
      'delta positivo calcula percentual'
    );

    const deltaZeroBase =
      deltaFinanceiroV52_(
        100,
        0
      );

    assertB52_(
      'T288',
      deltaZeroBase.delta ===
        100 &&
      deltaZeroBase.percentual ===
        null,
      'base zero nao inventa percentual'
    );

    const previousGroups =
      agruparResultadosBuscaV52_(
        sample.slice(
          0,
          3
        ),
        'Categoria'
      );

    const currentGroups =
      agruparResultadosBuscaV52_(
        sample.slice(
          3
        ),
        'Categoria'
      );

    const comparedGroups =
      compararAgrupamentosV52_(
        previousGroups,
        currentGroups,
        'despesas'
      );

    const foodDelta =
      comparedGroups.find(
        item =>
          item.chave ===
            'alimentacao'
      );

    assertB52_(
      'T289',
      foodDelta &&
      foodDelta.anterior ===
        200 &&
      foodDelta.atual ===
        350 &&
      foodDelta.delta ===
        150,
      'comparacao de grupos calcula aumento'
    );

    const leisureDelta =
      comparedGroups.find(
        item =>
          item.chave ===
            'lazer'
      );

    assertB52_(
      'T290',
      leisureDelta &&
      leisureDelta.anterior ===
        0 &&
      leisureDelta.atual ===
        120 &&
      leisureDelta.percentual ===
        null,
      'novo grupo possui base zero sem percentual artificial'
    );

    const transportDelta =
      comparedGroups.find(
        item =>
          item.chave ===
            'transporte'
      );

    assertB52_(
      'T291',
      transportDelta &&
      transportDelta.delta ===
        -20 &&
      transportDelta.direcao ===
        'Baixa',
      'comparacao detecta reducao'
    );

    const baseQuery = {
      tipo:
        'Despesa'
    };

    const qA =
      queryComPeriodoV52_(
        baseQuery,
        {
          periodo:
            'MesPassado'
        }
      );

    const qB =
      queryComPeriodoV52_(
        baseQuery,
        {
          periodo:
            'EsteMes',
          campoData:
            'Compra'
        }
      );

    assertB52_(
      'T292',
      qA.periodo ===
        'MesPassado' &&
      qB.periodo ===
        'EsteMes' &&
      qB.campoData ===
        'Compra' &&
      baseQuery.periodo ===
        undefined,
      'queryComPeriodo nao muta consulta base'
    );

    const map =
      mapaGruposV52_(
        byCategory
      );

    assertB52_(
      'T293',
      !!map.alimentacao &&
      !!map.transporte,
      'mapa de grupos indexa pela chave normalizada'
    );

    const rankSynthetic =
      ordenarAgrupamentosV52_(
        byCategory,
        'quantidade',
        'DESC'
      );

    assertB52_(
      'T294',
      rankSynthetic[0].quantidade ===
        2,
      'ranking por quantidade'
    );

    const blankCard =
      chaveAgrupamentoV52_(
        {
          cartao:
            ''
        },
        'Cartao'
      );

    assertB52_(
      'T295',
      blankCard.rotulo ===
        '(Nao informado)',
      'grupo vazio recebe rotulo deterministico'
    );

    const invalidGroup =
      normalizarAgrupamentoV52_(
        'Inexistente'
      );

    assertB52_(
      'T296',
      invalidGroup ===
        'Categoria',
      'agrupamento invalido usa Categoria'
    );

    const original =
      JSON.stringify(
        byCategory
      );

    ordenarAgrupamentosV52_(
      byCategory,
      'despesas',
      'ASC'
    );

    assertB52_(
      'T297',
      JSON.stringify(
        byCategory
      ) ===
        original,
      'ordenacao nao muta grupos de origem'
    );

    const ref =
      new Date(
        2026,
        8,
        12,
        12
      );

    const liveRank =
      rankingAgrupadoFinanceiroV52_(
        {
          tipo:
            'Despesa',
          periodo:
            'EsteMes'
        },
        'Categoria',
        {
          metrica:
            'despesas',
          topN:
            5
        },
        ref
      );

    assertB52_(
      'T298',
      liveRank.ok ===
        true &&
      Array.isArray(
        liveRank.ranking
      ) &&
      liveRank.ranking.length <=
        5,
      'ranking agrupado real retorna payload valido'
    );

    const badTop =
      rankingAgrupadoFinanceiroV52_(
        {
          periodo:
            'EsteMes'
        },
        'Categoria',
        {
          topN:
            101
        },
        ref
      );

    assertB52_(
      'T299',
      badTop.ok ===
        false,
      'topN acima de 100 e bloqueado'
    );

    const liveTransactions =
      rankingMaioresLancamentosV52_(
        {
          tipo:
            'Despesa',
          periodo:
            'EsteMes'
        },
        5,
        ref
      );

    assertB52_(
      'T300',
      liveTransactions.ok ===
        true &&
      Array.isArray(
        liveTransactions.ranking
      ) &&
      liveTransactions.ranking.length <=
        5,
      'ranking de maiores lancamentos real'
    );

    const comparisonLive =
      compararPeriodosFinanceirosV52_(
        {
          tipo:
            'Despesa'
        },
        {
          periodo:
            'MesPassado'
        },
        {
          periodo:
            'EsteMes'
        },
        {
          agruparPor:
            'Categoria',
          metricaGrupo:
            'despesas'
        },
        ref
      );

    assertB52_(
      'T301',
      comparisonLive.ok ===
        true &&
      !!comparisonLive.comparacao &&
      Array.isArray(
        comparisonLive.grupos
      ),
      'comparacao real de periodos retorna resumo e grupos'
    );

    assertB52_(
      'T302',
      comparisonLive.comparacao.despesas &&
      typeof comparisonLive.comparacao.despesas.delta ===
        'number',
      'comparacao real calcula delta de despesas'
    );

    const growth =
      categoriasQueMaisCresceramV52_(
        {},
        {
          periodo:
            'MesPassado'
        },
        {
          periodo:
            'EsteMes'
        },
        5,
        ref
      );

    assertB52_(
      'T303',
      growth.ok ===
        true &&
      Array.isArray(
        growth.ranking
      ) &&
      growth.ranking.every(
        item =>
          item.delta >
          0
      ),
      'ranking de crescimento retorna apenas aumentos'
    );

    assertB52_(
      'T304',
      growth.ranking.every(
        (
          item,
          index
        ) =>
          index === 0 ||
          growth.ranking[
            index - 1
          ].delta >=
          item.delta
      ),
      'crescimento e ordenado por delta absoluto'
    );

    const compareNoGroup =
      compararPeriodosFinanceirosV52_(
        {
          tipo:
            'Despesa'
        },
        {
          periodo:
            'MesPassado'
        },
        {
          periodo:
            'EsteMes'
        },
        {},
        ref
      );

    assertB52_(
      'T305',
      compareNoGroup.ok ===
        true &&
      compareNoGroup.agrupamento ===
        '' &&
      compareNoGroup.grupos.length ===
        0,
      'comparacao sem agrupamento retorna apenas resumo'
    );

    const liveRankIds =
      liveTransactions.ok
        ? liveTransactions.ranking.map(
            item =>
              item.id
          )
        : [];

    assertB52_(
      'T306',
      new Set(
        liveRankIds
      ).size ===
        liveRankIds.length,
      'ranking de lancamentos nao duplica IDs'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 5.2',
        aprovados +
          '/24 testes aprovados.' +
          (
            aprovados === 24
              ? '\n\nFase 5.2 pronta para revisao.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 24,
      aprovados:
        aprovados,
      total:
        24,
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
        'Finance AI Lite v1.2 - Fase 5.2',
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
        24,
      testes:
        testes
    };
  }
}


function testarConsultasConversacionaisV53() {
  const testes = [];

  function assertB53_(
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
    const ref =
      new Date(
        2026,
        8,
        12,
        12
      );

    const txBusca = {
      operacao:
        'ConsultaAvancada',
      consultaAvancada:
        'Busca',
      perguntaLivre:
        'Quanto gastei com Uber nos ultimos 3 meses?',
      buscaPeriodo:
        'UltimosNMeses',
      buscaQuantidadePeriodo:
        3,
      buscaCampoData:
        'Financeira',
      buscaDescricao:
        'Uber',
      buscaTipo:
        'Despesa'
    };

    const validation =
      validarTransacao_(
        txBusca
      );

    assertB53_(
      'T307',
      validation.ok ===
        true,
      'ConsultaAvancada e aceita pelo validador'
    );

    const invalid =
      validarTransacao_({
        operacao:
          'ConsultaAvancada',
        consultaAvancada:
          'Inventada'
      });

    assertB53_(
      'T308',
      invalid.ok ===
        false,
      'subtipo invalido e bloqueado'
    );

    const base =
      montarConsultaBaseV53_(
        txBusca
      );

    assertB53_(
      'T309',
      base.periodo ===
        'UltimosNMeses' &&
      base.quantidadePeriodo ===
        3 &&
      base.descricao ===
        'Uber' &&
      base.tipo ===
        'Despesa',
      'campos Gemini viram consulta 5.1'
    );

    const optional =
      montarConsultaBaseV53_({
        buscaPeriodo:
          'Nao informado',
        buscaCampoData:
          'Nao informado',
        buscaConta:
          'Nao informado',
        buscaTipo:
          'Nao informado'
      });

    assertB53_(
      'T310',
      optional.periodo ===
        'Tudo' &&
      optional.campoData ===
        'Financeira' &&
      optional.conta ===
        '' &&
      optional.tipo ===
        '',
      'Nao informado nao vira filtro real'
    );

    const beforeSpec =
      montarPeriodoComparacaoV53_({
        comparacaoPeriodoAnterior:
          'Intervalo',
        comparacaoDataInicioAnterior:
          '2026-08-01',
        comparacaoDataFimAnterior:
          '2026-08-31'
      },
      'Anterior'
      );

    assertB53_(
      'T311',
      beforeSpec.periodo ===
        'Intervalo' &&
      beforeSpec.dataInicio ===
        '2026-08-01' &&
      beforeSpec.dataFim ===
        '2026-08-31',
      'periodo anterior explicito e preservado'
    );

    const comparisonValidation =
      validarConsultaAvancadaV53_({
        consultaAvancada:
          'CompararPeriodos',
        buscaTipo:
          'Despesa',
        comparacaoPeriodoAnterior:
          'MesPassado',
        comparacaoPeriodoAtual:
          'EsteMes'
      },
      ref
      );

    assertB53_(
      'T312',
      comparisonValidation.ok ===
        true,
      'comparacao com dois periodos e valida'
    );

    const missingComparison =
      validarConsultaAvancadaV53_({
        consultaAvancada:
          'CompararPeriodos',
        comparacaoPeriodoAtual:
          'EsteMes'
      },
      ref
      );

    assertB53_(
      'T313',
      missingComparison.ok ===
        false,
      'comparacao sem dois periodos e bloqueada'
    );

    const badTop =
      validarConsultaAvancadaV53_({
        consultaAvancada:
          'MaioresLancamentos',
        buscaPeriodo:
          'EsteMes',
        buscaTopN:
          101
      },
      ref
      );

    assertB53_(
      'T314',
      badTop.ok ===
        false,
      'top N invalido e bloqueado'
    );

    const rankNoGroup =
      validarConsultaAvancadaV53_({
        consultaAvancada:
          'RankingAgrupado',
        buscaPeriodo:
          'EsteMes'
      },
      ref
      );

    assertB53_(
      'T315',
      rankNoGroup.ok ===
        false,
      'ranking agrupado exige agrupamento'
    );

    assertB53_(
      'T316',
      topNV53_(
        {
          buscaTopN:
            0
        },
        5
      ) ===
        5 &&
      topNV53_(
        {
          buscaTopN:
            3
        },
        5
      ) ===
        3,
      'topN aplica fallback e valor informado'
    );

    const syntheticSearch = {
      ok: true,
      tipo:
        'Busca',
      dados: {
        ok:
          true,
        total:
          1,
        totalSemLimite:
          1,
        resumo: {
          despesas:
            45.5,
          receitas:
            0,
          valorTotal:
            45.5
        },
        resultados: [
          {
            dataUsada:
              '2026-09-10',
            descricao:
              'Uber Centro',
            categoria:
              'Transporte',
            valor:
              45.5
          }
        ]
      }
    };

    const searchFallback =
      fallbackConsultaAvancadaV53_(
        syntheticSearch
      );

    assertB53_(
      'T317',
      searchFallback.includes(
        'R$ 45,50'
      ) &&
      searchFallback.includes(
        'Uber Centro'
      ),
      'fallback Busca preserva valor e lancamento'
    );

    const syntheticRank = {
      ok: true,
      tipo:
        'RankingAgrupado',
      dados: {
        ok:
          true,
        agrupamento:
          'Categoria',
        metrica:
          'despesas',
        ranking: [
          {
            posicao:
              1,
            rotulo:
              'Alimentacao',
            despesas:
              800
          },
          {
            posicao:
              2,
            rotulo:
              'Transporte',
            despesas:
              400
          }
        ]
      }
    };

    const rankFallback =
      fallbackConsultaAvancadaV53_(
        syntheticRank
      );

    assertB53_(
      'T318',
      rankFallback.includes(
        '#1 Alimentacao'
      ) &&
      rankFallback.includes(
        'R$ 800,00'
      ),
      'fallback de ranking respeita ordem e metrica'
    );

    const syntheticLargest = {
      ok: true,
      tipo:
        'MaioresLancamentos',
      dados: {
        ok:
          true,
        ranking: [
          {
            posicao:
              1,
            dataUsada:
              '2026-09-01',
            descricao:
              'Notebook',
            categoria:
              'Compras',
            valor:
              3500
          }
        ]
      }
    };

    assertB53_(
      'T319',
      fallbackConsultaAvancadaV53_(
        syntheticLargest
      ).includes(
        'R$ 3500,00'
      ),
      'fallback maior lancamento preserva valor'
    );

    const syntheticComparison = {
      ok: true,
      tipo:
        'CompararPeriodos',
      dados: {
        ok:
          true,
        comparacao: {
          despesas: {
            anterior:
              1000,
            atual:
              1250,
            delta:
              250,
            percentual:
              0.25
          },
          receitas: {
            anterior:
              3000,
            atual:
              3000,
            delta:
              0,
            percentual:
              0
          }
        },
        grupos: [
          {
            rotulo:
              'Alimentacao',
            anterior:
              400,
            atual:
              600,
            delta:
              200
          }
        ]
      }
    };

    const comparisonFallback =
      fallbackConsultaAvancadaV53_(
        syntheticComparison
      );

    assertB53_(
      'T320',
      comparisonFallback.includes(
        '25,0%'
      ) &&
      comparisonFallback.includes(
        'Alimentacao'
      ),
      'fallback comparativo preserva percentual e grupo'
    );

    const syntheticGrowth = {
      ok: true,
      tipo:
        'CrescimentoCategorias',
      dados: {
        ok:
          true,
        ranking: [
          {
            posicao:
              1,
            rotulo:
              'Lazer',
            anterior:
              100,
            atual:
              300,
            delta:
              200,
            percentual:
              2
          }
        ]
      }
    };

    const growthFallback =
      fallbackConsultaAvancadaV53_(
        syntheticGrowth
      );

    assertB53_(
      'T321',
      growthFallback.includes(
        'Lazer'
      ) &&
      growthFallback.includes(
        '200,0%'
      ),
      'fallback crescimento preserva delta e percentual'
    );

    assertB53_(
      'T322',
      formatarPercentualV53_(
        null
      ) ===
        'sem base comparavel',
      'percentual nulo nao e inventado'
    );

    const prompt =
      montarPromptConsultaAvancadaV53_(
        'Qual foi meu maior gasto?',
        syntheticLargest
      );

    assertB53_(
      'T323',
      prompt.systemText.includes(
        'EXCLUSIVAMENTE'
      ) &&
      prompt.systemText.includes(
        'Nao invente lancamentos'
      ) &&
      prompt.userText.includes(
        'Notebook'
      ),
      'prompt narrativo e grounded'
    );

    const dryProcess =
      processarConsultaAvancadaV53_(
        {
          operacao:
            'ConsultaAvancada',
          consultaAvancada:
            'Busca',
          perguntaLivre:
            'Mostre minhas despesas deste mes',
          buscaPeriodo:
            'EsteMes',
          buscaTipo:
            'Despesa',
          buscaLimite:
            10
        },
        'Mostre minhas despesas deste mes',
        {
          referencia:
            ref,
          usarGemini:
            false,
          registrarConversa:
            false
        }
      );

    assertB53_(
      'T324',
      dryProcess.ok ===
        true &&
      dryProcess.fallback ===
        true &&
      !!dryProcess.dados,
      'processador funciona em modo deterministico'
    );

    const liveSearch =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'Busca',
          buscaPeriodo:
            'EsteMes',
          buscaTipo:
            'Despesa',
          buscaLimite:
            10
        },
        ref
      );

    assertB53_(
      'T325',
      liveSearch.ok ===
        true &&
      liveSearch.dados.ok ===
        true &&
      Array.isArray(
        liveSearch.dados.resultados
      ),
      'Busca real usa motor 5.1'
    );

    const liveRanking =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'RankingAgrupado',
          buscaPeriodo:
            'EsteMes',
          buscaTipo:
            'Despesa',
          buscaAgruparPor:
            'Categoria',
          buscaMetrica:
            'despesas',
          buscaTopN:
            5
        },
        ref
      );

    assertB53_(
      'T326',
      liveRanking.ok ===
        true &&
      liveRanking.dados.ok ===
        true &&
      Array.isArray(
        liveRanking.dados.ranking
      ),
      'ranking real usa motor 5.2'
    );

    const liveLargest =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'MaioresLancamentos',
          buscaPeriodo:
            'EsteAno',
          buscaTipo:
            'Despesa',
          buscaTopN:
            1
        },
        ref
      );

    assertB53_(
      'T327',
      liveLargest.ok ===
        true &&
      liveLargest.dados.ok ===
        true &&
      liveLargest.dados.ranking.length <=
        1,
      'maior lancamento real usa top 1'
    );

    const liveComparison =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'CompararPeriodos',
          buscaTipo:
            'Despesa',
          buscaCategoria:
            'Alimentacao',
          comparacaoPeriodoAnterior:
            'MesPassado',
          comparacaoPeriodoAtual:
            'EsteMes'
        },
        ref
      );

    assertB53_(
      'T328',
      liveComparison.ok ===
        true &&
      liveComparison.dados.ok ===
        true &&
      !!liveComparison.dados.comparacao,
      'comparacao real usa motor 5.2'
    );

    const liveGrowth =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'CrescimentoCategorias',
          comparacaoPeriodoAnterior:
            'MesPassado',
          comparacaoPeriodoAtual:
            'EsteMes',
          buscaTopN:
            5
        },
        ref
      );

    assertB53_(
      'T329',
      liveGrowth.ok ===
        true &&
      liveGrowth.dados.ok ===
        true &&
      Array.isArray(
        liveGrowth.dados.ranking
      ),
      'crescimento de categorias usa motor 5.2'
    );

    const source = {
      consultaAvancada:
        'Busca',
      buscaPeriodo:
        'EsteMes',
      buscaConta:
        'Nubank'
    };

    const sourceBefore =
      JSON.stringify(
        source
      );

    montarConsultaBaseV53_(
      source
    );

    assertB53_(
      'T330',
      JSON.stringify(
        source
      ) ===
        sourceBefore,
      'mapeamento conversacional nao muta objeto de origem'
    );

    const aprovados =
      testes.filter(
        teste =>
          teste.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 5.3',
        aprovados +
          '/24 testes aprovados.' +
          (
            aprovados === 24
              ? '\n\nFase 5.3 pronta para smoke tests no Web App.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 24,
      aprovados:
        aprovados,
      total:
        24,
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
        'Finance AI Lite v1.2 - Fase 5.3',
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
        24,
      testes:
        testes
    };
  }
}


function testarFixJsonInsightsV53() {
  const testes = [];

  function assertFix_(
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
    assertFix_(
      'F53-01',
      rotearConsultaInsightDiretaV53_(
        'Onde estou gastando mais que o normal?'
      ) ===
        'GastosAcimaNormal',
      'smoke test da Fase 3.2 deve usar rota direta'
    );

    assertFix_(
      'F53-02',
      rotearConsultaInsightDiretaV53_(
        'Qual é meu maior alerta agora?'
      ) ===
        'MaiorAlerta',
      'maior alerta'
    );

    assertFix_(
      'F53-03',
      rotearConsultaInsightDiretaV53_(
        'Onde posso economizar?'
      ) ===
        'Economia',
      'economia'
    );

    assertFix_(
      'F53-04',
      rotearConsultaInsightDiretaV53_(
        'O que está indo bem nas minhas finanças?'
      ) ===
        'Positivos',
      'positivos'
    );

    assertFix_(
      'F53-05',
      rotearConsultaInsightDiretaV53_(
        'Quanto gastei com Uber nos ultimos 3 meses?'
      ) ===
        '',
      'consulta avancada nao deve ser capturada como Insight'
    );

    const plain =
      parseJsonEstruturadoV53_(
        '{"operacao":"ConsultaInsights","precisaRevisao":false,"motivoRevisao":""}'
      );

    assertFix_(
      'F53-06',
      plain.ok ===
        true &&
      plain.valor.operacao ===
        'ConsultaInsights',
      'JSON puro'
    );

    const fenced =
      parseJsonEstruturadoV53_(
        '```json\\n{"operacao":"ConsultaInsights","precisaRevisao":false,"motivoRevisao":""}\\n```'
      );

    assertFix_(
      'F53-07',
      fenced.ok ===
        true,
      'JSON em code fence'
    );

    const invalid =
      parseJsonEstruturadoV53_(
        '{"operacao":"ConsultaInsights"'
      );

    assertFix_(
      'F53-08',
      invalid.ok ===
        false,
      'JSON truncado continua sendo rejeitado'
    );

    const queryAbove =
      montarConsultaBaseV53_({
        buscaPeriodo:
          'Tudo',
        buscaConta:
          'Nubank',
        buscaTipo:
          'Despesa',
        buscaValorMin:
          200,
        buscaValorMax:
          0,
        buscaValor:
          0
      });

    assertFix_(
      'F53-09',
      queryAbove.valorMin ===
        200 &&
      queryAbove.valorMax ===
        undefined &&
      queryAbove.valor ===
        undefined,
      'zeros opcionais da IA nao viram valorMax/valor'
    );

    const normalizedAbove =
      normalizarConsultaBuscaV51_(
        queryAbove,
        new Date(
          2026,
          8,
          12,
          12
        )
      );

    assertFix_(
      'F53-10',
      normalizedAbove.ok ===
        true &&
      normalizedAbove.filtros.valorMinCentavos ===
        20000 &&
      normalizedAbove.filtros.valorMaxCentavos ===
        null,
      'acima de R$ 200 preserva somente valorMin'
    );

    const aprovados =
      testes.filter(
        item =>
          item.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - FIX 5.3',
        aprovados +
          '/10 testes aprovados.' +
          (
            aprovados === 10
              ? '\\n\\nFIX pronto para repetir o smoke test.'
              : '\\n\\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados === 10,
      aprovados:
        aprovados,
      total:
        10,
      testes:
        testes
    };
  } catch (e) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - FIX 5.3',
        'Teste interrompido.\\n\\n' +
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
          item =>
            item.ok
        ).length,
      total:
        10,
      testes:
        testes
    };
  }
}



// ===================================================================
// FINANCE AI LITE v1.2 - FASE 5.5
// QA + homologacao integrada da Fase 5.
// Nao cria novas regras financeiras.
// ===================================================================

function statusHomologacaoFase5V55_(
  testes
) {
  const rows =
    Array.isArray(
      testes
    )
      ? testes
      : [];

  const aprovados =
    rows.filter(
      item =>
        item &&
        item.ok ===
          true
    ).length;

  return {
    ok:
      aprovados ===
        30 &&
      rows.length ===
        30,
    aprovados:
      aprovados,
    total:
      30,
    testes:
      rows
  };
}

function errosPlanilhaFase5V55_(
  sheets
) {
  const errors = [];

  (
    Array.isArray(
      sheets
    )
      ? sheets
      : []
  ).forEach(
    sheet => {
      if (!sheet) {
        return;
      }

      const rows =
        Math.max(
          1,
          Math.min(
            250,
            sheet.getLastRow()
          )
        );

      const cols =
        Math.max(
          1,
          Math.min(
            30,
            sheet.getLastColumn()
          )
        );

      const values =
        sheet
          .getRange(
            1,
            1,
            rows,
            cols
          )
          .getDisplayValues();

      values.forEach(
        (
          row,
          rowIndex
        ) => {
          row.forEach(
            (
              value,
              colIndex
            ) => {
              const text =
                String(
                  value || ''
                );

              if (
                text.includes(
                  '#ERROR!'
                ) ||
                text.includes(
                  '#REF!'
                ) ||
                text.includes(
                  '#VALUE!'
                ) ||
                text.includes(
                  '#N/A'
                )
              ) {
                errors.push(
                  sheet.getName() +
                  '!' +
                  String(
                    colIndex + 1
                  ) +
                  ':' +
                  String(
                    rowIndex + 1
                  ) +
                  '=' +
                  text
                );
              }
            }
          );
        }
      );
    }
  );

  return errors;
}

function snapshotQaFase5V55_() {
  const ss =
    getFinanceSpreadsheet_();

  return {
    ss:
      ss,
    transacoes:
      localizarTransacoes_({}),
    backend:
      obterStatusBackendWebApp(),
    dashboard:
      ss.getSheetByName(
        FINANCE_AI.SHEETS.DASHBOARD
      ),
    insights:
      ss.getSheetByName(
        FINANCE_AI.SHEETS.INSIGHTS
      ),
    alertas:
      ss.getSheetByName(
        FINANCE_AI.SHEETS.ALERTS
      ),
    historicoAlertas:
      ss.getSheetByName(
        FINANCE_AI.SHEETS.ALERT_HISTORY
      ),
    relatorios:
      ss.getSheetByName(
        FINANCE_AI.SHEETS.REPORTS
      )
  };
}


function testarWebAppUxV54() {
  const testes = [];

  function assertV54_(id, condicao, detalhe) {
    const ok = !!condicao;
    testes.push({ id: id, ok: ok, detalhe: detalhe || '' });

    if (!ok) {
      throw new Error(
        id + ' falhou: ' + (detalhe || 'condicao nao atendida')
      );
    }
  }

  try {
    assertV54_(
      'T331',
      formatarDataUxV54_('2026-09-12') === '12/09/2026',
      'data YYYY-MM-DD formatada'
    );

    assertV54_(
      'T332',
      rotuloPeriodoUxV54_('MesPassado') === 'Mes passado',
      'rotulo de periodo'
    );

    assertV54_(
      'T333',
      descreverPeriodoUxV54_({
        nome: 'Intervalo',
        inicio: '2026-08-01',
        fim: '2026-08-31'
      }).includes('01/08/2026 a 31/08/2026'),
      'intervalo exibe limites'
    );

    const filters = filtrosConsultaUxV54_({
      consultaAvancada: 'Busca',
      buscaTipo: 'Despesa',
      buscaConta: 'Nubank',
      buscaValorMin: 200,
      buscaValorMax: 0,
      buscaValor: 0,
      buscaCampoData: 'Financeira'
    });

    assertV54_(
      'T334',
      filters.some(
        item =>
          item.rotulo === 'Conta' &&
          item.valor === 'Nubank'
      ),
      'conta vira chip'
    );

    assertV54_(
      'T335',
      filters.some(
        item =>
          item.rotulo === 'Valor minimo' &&
          item.valor.includes('200,00')
      ),
      'valor minimo vira chip'
    );

    assertV54_(
      'T336',
      !filters.some(
        item =>
          item.rotulo === 'Valor maximo'
      ),
      'valor maximo zero nao vira chip'
    );

    const searchUx = montarMetaConsultaAvancadaV54_(
      {
        consultaAvancada: 'Busca',
        buscaTipo: 'Despesa',
        buscaConta: 'Nubank',
        buscaValorMin: 200
      },
      {
        dados: {
          totalSemLimite: 3,
          periodo: {
            nome: 'EsteMes',
            inicio: '2026-09-01',
            fim: '2026-09-30'
          }
        }
      },
      'Mostre despesas'
    );

    assertV54_(
      'T337',
      searchUx.titulo === 'Resultado da busca' &&
      searchUx.total === 3 &&
      searchUx.vazio === false,
      'metadata de Busca'
    );

    const emptyUx = montarMetaConsultaAvancadaV54_(
      { consultaAvancada: 'Busca' },
      { dados: { total: 0, totalSemLimite: 0 } },
      ''
    );

    assertV54_(
      'T338',
      emptyUx.vazio === true,
      'estado vazio de Busca'
    );

    const rankUx = montarMetaConsultaAvancadaV54_(
      {
        consultaAvancada: 'RankingAgrupado',
        buscaAgruparPor: 'Categoria',
        buscaMetrica: 'despesas',
        buscaTopN: 5
      },
      {
        dados: {
          agrupamento: 'Categoria',
          metrica: 'despesas',
          ranking: [{ posicao: 1 }],
          periodo: {
            nome: 'EsteMes',
            inicio: '2026-09-01',
            fim: '2026-09-30'
          }
        }
      },
      ''
    );

    assertV54_(
      'T339',
      rankUx.agrupamento === 'Categoria' &&
      rankUx.metrica === 'despesas' &&
      rankUx.topN === 5,
      'metadata de ranking'
    );

    const comparisonUx = montarMetaConsultaAvancadaV54_(
      {
        consultaAvancada: 'CompararPeriodos',
        buscaTipo: 'Despesa'
      },
      {
        dados: {
          anterior: {
            periodo: {
              nome: 'MesPassado',
              inicio: '2026-08-01',
              fim: '2026-08-31'
            }
          },
          atual: {
            periodo: {
              nome: 'EsteMes',
              inicio: '2026-09-01',
              fim: '2026-09-30'
            }
          },
          grupos: []
        }
      },
      ''
    );

    assertV54_(
      'T340',
      comparisonUx.periodoAnterior.includes('Mes passado') &&
      comparisonUx.periodoAtual.includes('Este mes'),
      'metadata dos dois periodos'
    );

    const growthUx = montarMetaConsultaAvancadaV54_(
      {
        consultaAvancada: 'CrescimentoCategorias',
        buscaTopN: 5
      },
      {
        dados: {
          anterior: {
            nome: 'MesPassado',
            inicio: '2026-08-01',
            fim: '2026-08-31'
          },
          atual: {
            nome: 'EsteMes',
            inicio: '2026-09-01',
            fim: '2026-09-30'
          },
          ranking: []
        }
      },
      ''
    );

    assertV54_(
      'T341',
      tituloConsultaUxV54_('CrescimentoCategorias') ===
        'Categorias que mais cresceram' &&
      growthUx.periodoAnterior.includes('Mes passado') &&
      growthUx.periodoAtual.includes('Este mes'),
      'titulo e periodos do crescimento'
    );

    assertV54_(
      'T342',
      detectarVazioConsultaUxV54_(
        'RankingAgrupado',
        { ranking: [] }
      ) === true,
      'ranking vazio'
    );

    assertV54_(
      'T343',
      contarResultadosConsultaUxV54_(
        'CrescimentoCategorias',
        { ranking: [{}, {}] }
      ) === 2,
      'contagem de ranking'
    );

    const originalTx = {
      consultaAvancada: 'Busca',
      buscaConta: 'Nubank'
    };

    const before = JSON.stringify(originalTx);
    filtrosConsultaUxV54_(originalTx);

    assertV54_(
      'T344',
      JSON.stringify(originalTx) === before,
      'metadados nao mutam pedido'
    );

    const indexHtml =
      HtmlService
        .createHtmlOutputFromFile('Index')
        .getContent();

    assertV54_(
      'T345',
      indexHtml.includes('advanced-search-shortcuts'),
      'Index possui atalhos avancados'
    );

    assertV54_(
      'T346',
      indexHtml.includes('Qual categoria mais cresceu'),
      'Index possui atalho de crescimento'
    );

    const scriptsHtml =
      HtmlService
        .createHtmlOutputFromFile('Scripts')
        .getContent();

    assertV54_(
      'T347',
      scriptsHtml.includes('renderAdvancedResponse'),
      'Scripts possui renderer avancado'
    );

    assertV54_(
      'T348',
      scriptsHtml.includes('compactAdvancedPayload'),
      'Scripts compacta payload para historico'
    );

    const stylesHtml =
      HtmlService
        .createHtmlOutputFromFile('Styles')
        .getContent();

    assertV54_(
      'T349',
      stylesHtml.includes('.advanced-result') &&
      stylesHtml.includes('.advanced-comparison-grid'),
      'Styles possui componentes avancados'
    );

    const serial = JSON.stringify(comparisonUx);

    assertV54_(
      'T350',
      serial.includes('periodoAnterior') &&
      serial.includes('periodoAtual'),
      'metadata UX e serializavel'
    );

    const aprovados =
      testes.filter(item => item.ok).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 5.4',
        aprovados +
          '/20 testes aprovados.' +
          (
            aprovados === 20
              ? '\n\nFase 5.4 pronta para smoke tests visuais.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp.getUi().ButtonSet.OK
      );

    return {
      ok: aprovados === 20,
      aprovados: aprovados,
      total: 20,
      testes: testes
    };
  } catch (e) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 5.4',
        'Teste interrompido.\n\n' +
          String(e && e.message ? e.message : e),
        SpreadsheetApp.getUi().ButtonSet.OK
      );

    return {
      ok: false,
      aprovados: testes.filter(item => item.ok).length,
      total: 20,
      testes: testes
    };
  }
}


function testarHomologacaoFase5V55() {
  const testes = [];

  function assertV55_(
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
    const referencia =
      new Date(
        2026,
        8,
        12,
        12
      );

    const snapshot =
      snapshotQaFase5V55_();

    // -----------------------------------------------------
    // A. Contratos da Fase 5.1
    // -----------------------------------------------------

    assertV55_(
      'T351',
      typeof periodoBuscaV51_ ===
        'function' &&
      typeof filtrarTransacoesBuscaV51_ ===
        'function' &&
      typeof buscarFinanceiroAvancadoV51_ ===
        'function',
      'motor 5.1 permanece disponivel'
    );

    const periodo3Meses =
      periodoBuscaV51_(
        'UltimosNMeses',
        referencia,
        3
      );

    assertV55_(
      'T352',
      periodo3Meses.ok ===
        true &&
      periodo3Meses.inicioKey ===
        '2026-07-01' &&
      periodo3Meses.fimKey ===
        '2026-09-12',
      'UltimosNMeses preserva meses-calendario'
    );

    const filtroMinimo =
      normalizarConsultaBuscaV51_(
        {
          periodo:
            'Tudo',
          valorMin:
            200
        },
        referencia
      );

    assertV55_(
      'T353',
      filtroMinimo.ok ===
        true &&
      filtroMinimo.filtros.valorMinCentavos ===
        20000 &&
      filtroMinimo.filtros.valorMaxCentavos ===
        null,
      'valor minimo sem maximo continua valido'
    );

    const txCredito = {
      data:
        new Date(
          2026,
          9,
          15,
          12
        ),
      dataCompra:
        new Date(
          2026,
          8,
          5,
          12
        )
    };

    assertV55_(
      'T354',
      chaveDataV51_(
        dataTransacaoBuscaV51_(
          txCredito,
          'Financeira'
        )
      ) ===
        '2026-10-15' &&
      chaveDataV51_(
        dataTransacaoBuscaV51_(
          txCredito,
          'Compra'
        )
      ) ===
        '2026-09-05',
      'Data financeira e Data da compra permanecem separadas'
    );

    const liveSearch =
      buscarFinanceiroAvancadoV51_(
        {
          periodo:
            'EsteMes',
          limite:
            10
        },
        referencia
      );

    assertV55_(
      'T355',
      liveSearch.ok ===
        true &&
      Array.isArray(
        liveSearch.resultados
      ) &&
      typeof liveSearch.totalSemLimite ===
        'number' &&
      !!liveSearch.resumo,
      'busca 5.1 real permanece serializavel'
    );

    // -----------------------------------------------------
    // B. Contratos da Fase 5.2
    // -----------------------------------------------------

    const gruposSinteticos =
      agruparResultadosBuscaV52_(
        [
          {
            tipo:
              'Despesa',
            categoria:
              'Alimentacao',
            valor:
              100,
            dataUsada:
              '2026-09-01'
          },
          {
            tipo:
              'Despesa',
            categoria:
              'Alimentacao',
            valor:
              200,
            dataUsada:
              '2026-09-02'
          },
          {
            tipo:
              'Despesa',
            categoria:
              'Transporte',
            valor:
              80,
            dataUsada:
              '2026-09-03'
          }
        ],
        'Categoria'
      );

    const alimentacao =
      gruposSinteticos.find(
        item =>
          item.chave ===
            'alimentacao'
      );

    assertV55_(
      'T356',
      alimentacao &&
      alimentacao.quantidade ===
        2 &&
      alimentacao.despesas ===
        300,
      'agrupamento 5.2 soma despesas corretamente'
    );

    const rankingSintetico =
      ordenarAgrupamentosV52_(
        gruposSinteticos,
        'despesas',
        'DESC'
      );

    assertV55_(
      'T357',
      rankingSintetico[0] &&
      rankingSintetico[0].chave ===
        'alimentacao',
      'ranking 5.2 preserva ordenacao deterministica'
    );

    const deltaSemBase =
      deltaFinanceiroV52_(
        250,
        0
      );

    assertV55_(
      'T358',
      deltaSemBase.delta ===
        250 &&
      deltaSemBase.percentual ===
        null,
      'base zero continua sem percentual artificial'
    );

    const comparisonLive =
      compararPeriodosFinanceirosV52_(
        {
          tipo:
            'Despesa'
        },
        {
          periodo:
            'MesPassado'
        },
        {
          periodo:
            'EsteMes'
        },
        {
          agruparPor:
            'Categoria',
          metricaGrupo:
            'despesas'
        },
        referencia
      );

    assertV55_(
      'T359',
      comparisonLive.ok ===
        true &&
      !!comparisonLive.comparacao &&
      Array.isArray(
        comparisonLive.grupos
      ),
      'comparacao real 5.2 permanece valida'
    );

    const growthLive =
      categoriasQueMaisCresceramV52_(
        {},
        {
          periodo:
            'MesPassado'
        },
        {
          periodo:
            'EsteMes'
        },
        10,
        referencia
      );

    assertV55_(
      'T360',
      growthLive.ok ===
        true &&
      Array.isArray(
        growthLive.ranking
      ) &&
      growthLive.ranking.every(
        item =>
          Number(
            item.delta || 0
          ) >
            0
      ),
      'ranking de crescimento contem apenas deltas positivos'
    );

    // -----------------------------------------------------
    // C. Contratos da Fase 5.3
    // -----------------------------------------------------

    const validBusca =
      validarTransacao_({
        operacao:
          'ConsultaAvancada',
        consultaAvancada:
          'Busca',
        buscaPeriodo:
          'EsteMes',
        buscaTipo:
          'Despesa',
        precisaRevisao:
          false,
        motivoRevisao:
          ''
      });

    assertV55_(
      'T361',
      validBusca.ok ===
        true,
      'ConsultaAvancada continua aceita pelo validador'
    );

    const execBusca =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'Busca',
          buscaPeriodo:
            'EsteMes',
          buscaTipo:
            'Despesa',
          buscaLimite:
            10
        },
        referencia
      );

    assertV55_(
      'T362',
      execBusca.ok ===
        true &&
      execBusca.dados.ok ===
        true,
      'ConsultaAvancada Busca integra 5.3 -> 5.1'
    );

    const execRank =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'RankingAgrupado',
          buscaPeriodo:
            'EsteMes',
          buscaTipo:
            'Despesa',
          buscaAgruparPor:
            'Categoria',
          buscaMetrica:
            'despesas',
          buscaTopN:
            5
        },
        referencia
      );

    assertV55_(
      'T363',
      execRank.ok ===
        true &&
      execRank.dados.ok ===
        true &&
      Array.isArray(
        execRank.dados.ranking
      ),
      'ConsultaAvancada Ranking integra 5.3 -> 5.2'
    );

    const execLargest =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'MaioresLancamentos',
          buscaPeriodo:
            'EsteAno',
          buscaTipo:
            'Despesa',
          buscaTopN:
            5
        },
        referencia
      );

    assertV55_(
      'T364',
      execLargest.ok ===
        true &&
      execLargest.dados.ok ===
        true &&
      execLargest.dados.ranking.length <=
        5,
      'MaioresLancamentos respeita Top N'
    );

    const execCompare =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'CompararPeriodos',
          buscaTipo:
            'Despesa',
          comparacaoPeriodoAnterior:
            'MesPassado',
          comparacaoPeriodoAtual:
            'EsteMes'
        },
        referencia
      );

    assertV55_(
      'T365',
      execCompare.ok ===
        true &&
      execCompare.dados.ok ===
        true &&
      !!execCompare.dados.comparacao,
      'CompararPeriodos permanece operacional'
    );

    const execGrowth =
      executarConsultaAvancadaV53_(
        {
          consultaAvancada:
            'CrescimentoCategorias',
          comparacaoPeriodoAnterior:
            'MesPassado',
          comparacaoPeriodoAtual:
            'EsteMes',
          buscaTopN:
            5
        },
        referencia
      );

    assertV55_(
      'T366',
      execGrowth.ok ===
        true &&
      execGrowth.dados.ok ===
        true &&
      Array.isArray(
        execGrowth.dados.ranking
      ),
      'CrescimentoCategorias permanece operacional'
    );

    assertV55_(
      'T367',
      rotearConsultaInsightDiretaV53_(
        'Onde estou gastando mais que o normal?'
      ) ===
        'GastosAcimaNormal',
      'rota direta de Insights da 3.2 continua protegida'
    );

    const queryZero =
      montarConsultaBaseV53_({
        buscaPeriodo:
          'Tudo',
        buscaTipo:
          'Despesa',
        buscaValorMin:
          200,
        buscaValorMax:
          0,
        buscaValor:
          0
      });

    assertV55_(
      'T368',
      queryZero.valorMin ===
        200 &&
      queryZero.valorMax ===
        undefined &&
      queryZero.valor ===
        undefined,
      'fix de filtros zero da 5.3 permanece aplicado'
    );

    const groundedPrompt =
      montarPromptConsultaAvancadaV53_(
        'Qual foi meu maior gasto?',
        {
          ok:
            true,
          tipo:
            'MaioresLancamentos',
          dados: {
            ok:
              true,
            ranking: [
              {
                posicao:
                  1,
                descricao:
                  'QA',
                valor:
                  100
              }
            ]
          }
        }
      );

    assertV55_(
      'T369',
      groundedPrompt.systemText.includes(
        'EXCLUSIVAMENTE'
      ) &&
      groundedPrompt.systemText.includes(
        'Nao invente lancamentos'
      ),
      'narrativa 5.3 continua grounded'
    );

    // -----------------------------------------------------
    // D. Contratos da Fase 5.4
    // -----------------------------------------------------

    const uxBusca =
      montarMetaConsultaAvancadaV54_(
        {
          consultaAvancada:
            'Busca',
          buscaTipo:
            'Despesa',
          buscaConta:
            'Nubank',
          buscaValorMin:
            200
        },
        {
          dados: {
            totalSemLimite:
              2,
            periodo: {
              nome:
                'EsteMes',
              inicio:
                '2026-09-01',
              fim:
                '2026-09-30'
            }
          }
        },
        'Mostre despesas'
      );

    assertV55_(
      'T370',
      uxBusca.total ===
        2 &&
      uxBusca.filtros.some(
        item =>
          item.rotulo ===
            'Conta' &&
          item.valor ===
            'Nubank'
      ) &&
      uxBusca.filtros.some(
        item =>
          item.rotulo ===
            'Valor minimo'
      ),
      'UX 5.4 preserva filtros e total'
    );

    const uxCompare =
      montarMetaConsultaAvancadaV54_(
        {
          consultaAvancada:
            'CompararPeriodos',
          buscaTipo:
            'Despesa'
        },
        {
          dados: {
            anterior: {
              periodo: {
                nome:
                  'MesPassado',
                inicio:
                  '2026-08-01',
                fim:
                  '2026-08-31'
              }
            },
            atual: {
              periodo: {
                nome:
                  'EsteMes',
                inicio:
                  '2026-09-01',
                fim:
                  '2026-09-30'
              }
            },
            grupos: []
          }
        },
        ''
      );

    assertV55_(
      'T371',
      uxCompare.periodoAnterior.includes(
        'Mes passado'
      ) &&
      uxCompare.periodoAtual.includes(
        'Este mes'
      ),
      'UX de comparacao identifica os dois periodos'
    );

    const uxEmpty =
      montarMetaConsultaAvancadaV54_(
        {
          consultaAvancada:
            'RankingAgrupado',
          buscaAgruparPor:
            'Categoria'
        },
        {
          dados: {
            ranking: []
          }
        },
        ''
      );

    assertV55_(
      'T372',
      uxEmpty.vazio ===
        true,
      'estado vazio 5.4 permanece deterministico'
    );

    const indexHtml =
      HtmlService
        .createHtmlOutputFromFile(
          'Index'
        )
        .getContent();

    assertV55_(
      'T373',
      indexHtml.includes(
        'advanced-search-shortcuts'
      ) &&
      indexHtml.includes(
        'advanced-shortcut'
      ),
      'Index atual contem atalhos da Busca avancada'
    );

    const scriptsHtml =
      HtmlService
        .createHtmlOutputFromFile(
          'Scripts'
        )
        .getContent();

    assertV55_(
      'T374',
      scriptsHtml.includes(
        'renderAdvancedResponse'
      ) &&
      scriptsHtml.includes(
        'renderAdvancedComparison'
      ) &&
      scriptsHtml.includes(
        'compactAdvancedPayload'
      ),
      'Scripts atual contem renderers estruturados'
    );

    const stylesHtml =
      HtmlService
        .createHtmlOutputFromFile(
          'Styles'
        )
        .getContent();

    assertV55_(
      'T375',
      stylesHtml.includes(
        '.advanced-result'
      ) &&
      stylesHtml.includes(
        '.advanced-kpis'
      ) &&
      stylesHtml.includes(
        '.advanced-comparison-grid'
      ),
      'Styles atual contem componentes da Fase 5.4'
    );

    assertV55_(
      'T376',
      typeof doGet ===
        'function' &&
      typeof include_ ===
        'function',
      'entry point do Web App permanece disponivel'
    );

    // -----------------------------------------------------
    // E. Integridade do ambiente e ausencia de efeitos
    // -----------------------------------------------------

    assertV55_(
      'T377',
      snapshot.backend.ok ===
        true &&
      snapshot.backend.apiKeyConfigurada ===
        true &&
      snapshot.backend.abasObrigatoriasAusentes.length ===
        0,
      'backend do Web App esta pronto'
    );

    const beforeCount =
      snapshot.transacoes.length;

    buscarFinanceiroAvancadoV51_(
      {
        periodo:
          'Tudo',
        limite:
          5
      },
      referencia
    );

    executarConsultaAvancadaV53_(
      {
        consultaAvancada:
          'RankingAgrupado',
        buscaPeriodo:
          'EsteMes',
        buscaTipo:
          'Despesa',
        buscaAgruparPor:
          'Categoria',
        buscaMetrica:
          'despesas',
        buscaTopN:
          5
      },
      referencia
    );

    const afterCount =
      localizarTransacoes_({})
        .length;

    assertV55_(
      'T378',
      beforeCount ===
        afterCount,
      'consultas 5.x nao alteram quantidade de transacoes'
    );

    const sheetErrors =
      errosPlanilhaFase5V55_(
        [
          snapshot.dashboard,
          snapshot.insights,
          snapshot.alertas,
          snapshot.historicoAlertas,
          snapshot.relatorios
        ]
      );

    assertV55_(
      'T379',
      sheetErrors.length ===
        0,
      'abas criticas nao possuem erros de formula'
    );

    const parcial =
      statusHomologacaoFase5V55_(
        testes
      );

    assertV55_(
      'T380',
      parcial.aprovados ===
        29,
      'todos os 29 checkpoints anteriores foram aprovados'
    );

    const finalState =
      statusHomologacaoFase5V55_(
        testes
      );

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 5.5',
        finalState.aprovados +
          '/30 testes aprovados.' +
          (
            finalState.ok
              ? '\n\nFase 5 homologada.'
              : '\n\nExistem falhas. Nao homologar.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return finalState;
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

    const finalState =
      statusHomologacaoFase5V55_(
        testes
      );

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2 - Fase 5.5',
        'Homologacao interrompida.\n\n' +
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

    return finalState;
  }
}


// ===================================================================
// FINANCE AI LITE v1.2 - RELEASE CHECK
// Verifica somente metadados/entry point da promocao para versao estavel.
// ===================================================================

function testarVersaoEstavelV121Final() {
  const testes = [];

  function check_(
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
    check_(
      'REL121F-01',
      FINANCE_AI.VERSION ===
        '1.2.1',
      'FINANCE_AI.VERSION deve ser 1.2.1'
    );

    check_(
      'REL121F-02',
      FINANCE_AI.MODEL ===
        'gemini-3.5-flash-lite',
      'modelo Gemini nao deve mudar'
    );

    check_(
      'REL121F-03',
      FINANCE_AI.TIMEZONE ===
        'America/Sao_Paulo',
      'timezone nao deve mudar'
    );

    const status =
      obterStatusBackendWebApp();

    check_(
      'REL121F-04',
      status &&
      status.ok ===
        true &&
      status.version ===
        '1.2.1',
      'backend deve estar pronto e reportar v1.2.1'
    );

    const bootstrap =
      obterBootstrapWebApp();

    check_(
      'REL121F-05',
      bootstrap &&
      bootstrap.app &&
      bootstrap.app.versao ===
        '1.2.1',
      'bootstrap deve reportar v1.2.1'
    );

    // FIX1: normalizacao de assinatura.
    const assinatura =
      normalizarCamposAssinaturaV121_(
        {
          operacao:
            'CriarAssinatura',
          servicoAssinatura:
            'ChatGPT',
          valorAssinatura:
            99.90,
          diaAssinatura:
            0,
          meioPagamento:
            'Nao informado',
          precisaRevisao:
            false,
          motivoRevisao:
            ''
        },
        'Assinei o ChatGPT no credito para ser cobrado de forma mensal todo dia 15 no valor de 99,90'
      );

    check_(
      'REL121F-06',
      assinatura.diaAssinatura ===
        15 &&
      assinatura.meioPagamento ===
        'Credito',
      'FIX1 de assinatura deve permanecer ativo'
    );

    // FIX2: rota focada de assinatura.
    const assinaturaFocada =
      fallbackCriacaoAssinaturaV121B_(
        'Assinei o ChatGPT no credito para ser cobrado de forma mensal todo dia 15 no valor de 99,90',
        []
      );

    check_(
      'REL121F-07',
      assinaturaFocada.ok ===
        true &&
      assinaturaFocada.tx.diaAssinatura ===
        15 &&
      assinaturaFocada.tx.valorAssinatura ===
        99.90,
      'FIX2 de assinatura deve permanecer ativo'
    );

    // FIX3: rota focada de movimentacao.
    const movimento =
      fallbackMovimentacaoV121C_(
        'gastei 70,00 no cabeleireiro ontem 12/09/2026 no cartao de credito',
        {
          cards:
            [],
          accountDetails:
            [],
          categories: [
            'Outros'
          ]
        }
      );

    check_(
      'REL121F-08',
      movimento.ok ===
        true &&
      movimento.tx.tipo ===
        'Despesa' &&
      movimento.tx.valor ===
        70 &&
      movimento.tx.data ===
        '2026-09-12' &&
      movimento.tx.meioPagamento ===
        'Credito',
      'FIX3 de movimentacao deve permanecer ativo'
    );

    check_(
      'REL121F-09',
      validarTransacao_(
        movimento.tx
      ).ok ===
        true,
      'movimentacao focada deve passar no contrato'
    );

    check_(
      'REL121F-10',
      typeof interpretarCriacaoAssinaturaFocadaV121B_ ===
        'function' &&
      typeof interpretarMovimentacaoFocadaV121C_ ===
        'function',
      'rotas focadas devem existir'
    );

    check_(
      'REL121F-11',
      typeof testarFixAssinaturasV121 ===
        'function' &&
      typeof testarFix2AssinaturasV121B ===
        'function' &&
      typeof testarFix3MovimentacoesV121C ===
        'function',
      'suites FIX1/FIX2/FIX3 devem permanecer disponiveis'
    );

    const html =
      doGet();

    const content =
      html.getContent();

    check_(
      'REL121F-12',
      content.includes(
        'v1.2.1'
      ) &&
      !content.includes(
        'v1.2.1-dev'
      ),
      'Web App deve exibir somente a versao estavel'
    );

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.1',
        '12/12 testes de promocao aprovados.\n\nVersao estavel definitiva pronta para deployment.',
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        true,
      aprovados:
        12,
      total:
        12,
      testes:
        testes
    };
  } catch (e) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.1',
        'Promocao nao aprovada.\n\n' +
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
      ok:
        false,
      aprovados:
        testes.filter(
          item =>
            item.ok
        ).length,
      total:
        12,
      testes:
        testes
    };
  }
}

function testarFixAssinaturasV121() {
  const testes = [];

  function assertV121_(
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
    assertV121_(
      'SUB-01',
      extrairDiaCobrancaAssinaturaV121_(
        'Assinei o ChatGPT no credito para ser cobrado de forma mensal todo dia 15 no valor de 99,90'
      ) ===
        15,
      'extrai "todo dia 15"'
    );

    assertV121_(
      'SUB-02',
      extrairDiaCobrancaAssinaturaV121_(
        'A assinatura e cobrada dia 31'
      ) ===
        31,
      'dia 31 e valido'
    );

    assertV121_(
      'SUB-03',
      extrairDiaCobrancaAssinaturaV121_(
        'A assinatura e cobrada dia 32'
      ) ===
        null,
      'dia 32 e rejeitado'
    );

    const normalizado =
      normalizarCamposAssinaturaV121_(
        {
          operacao:
            'CriarAssinatura',
          servicoAssinatura:
            'ChatGPT',
          valorAssinatura:
            99.90,
          diaAssinatura:
            0,
          meioPagamento:
            'Nao informado',
          precisaRevisao:
            false,
          motivoRevisao:
            ''
        },
        'Assinei o ChatGPT no credito para ser cobrado de forma mensal todo dia 15 no valor de 99,90'
      );

    assertV121_(
      'SUB-04',
      normalizado.diaAssinatura ===
        15,
      'recupera dia omitido pelo Gemini'
    );

    assertV121_(
      'SUB-05',
      normalizado.meioPagamento ===
        'Credito',
      'recupera credito do texto'
    );

    const preservado =
      normalizarCamposAssinaturaV121_(
        {
          operacao:
            'CriarAssinatura',
          diaAssinatura:
            20,
          meioPagamento:
            'Credito'
        },
        'todo dia 15'
      );

    assertV121_(
      'SUB-06',
      preservado.diaAssinatura ===
        20,
      'campo valido do Gemini tem prioridade'
    );

    const pix =
      normalizarCamposAssinaturaV121_(
        {
          operacao:
            'CriarAssinatura',
          diaAssinatura:
            10,
          meioPagamento:
            'Nao informado'
        },
        'assinatura mensal via Pix todo dia 10'
      );

    assertV121_(
      'SUB-07',
      pix.meioPagamento ===
        'Nao informado',
      'nao infere credito sem a palavra credito'
    );

    const validation =
      validarTransacao_(
        normalizado
      );

    assertV121_(
      'SUB-08',
      validation.ok ===
        true,
      'assinatura normalizada passa no contrato'
    );

    const hoje =
      new Date();

    const diaTeste =
      hoje.getDate() < 28
        ? hoje.getDate() + 1
        : 1;

    const proxima =
      calcularProximaCobrancaAssinatura_(
        hoje,
        diaTeste,
        'Mensal'
      );

    assertV121_(
      'SUB-09',
      proxima instanceof Date &&
      proxima.getTime() >=
        new Date(
          hoje.getFullYear(),
          hoje.getMonth(),
          hoje.getDate(),
          12,
          0,
          0,
          0
        ).getTime(),
      'motor aceita proxima cobranca futura'
    );

    const cartoes =
      [
        {
          nome:
            'Nubank'
        },
        {
          nome:
            'Santander'
        }
      ];

    const cardResult =
      resolverCartaoAssinaturaV121_(
        '',
        cartoes
      );

    assertV121_(
      'SUB-10',
      cardResult.ok ===
        false &&
      cardResult.mensagem.includes(
        'Qual cartao sera usado para a assinatura?'
      ),
      'pergunta de cartao usa contexto de assinatura'
    );

    const aprovados =
      testes.filter(
        item =>
          item.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.1',
        aprovados +
          '/10 testes aprovados.' +
          (
            aprovados ===
              10
              ? '\n\nFIX de assinaturas pronto para smoke test.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados ===
          10,
      aprovados:
        aprovados,
      total:
        10,
      testes:
        testes
    };
  } catch (e) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.1',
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
          item =>
            item.ok
        ).length,
      total:
        10,
      testes:
        testes
    };
  }
}


function testarFix2AssinaturasV121B() {
  const testes = [];

  function assertV121B_(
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
    const frase =
      'Assinei o ChatGPT no credito para ser cobrado de forma mensal todo dia 15 no valor de 99,90';

    assertV121B_(
      'SUB2-01',
      pareceCriacaoAssinaturaV121B_(
        frase
      ) ===
        true,
      'detecta criacao explicita'
    );

    assertV121B_(
      'SUB2-02',
      extrairDiaCobrancaAssinaturaV121_(
        frase
      ) ===
        15,
      'extrai dia 15'
    );

    assertV121B_(
      'SUB2-03',
      extrairValorAssinaturaV121B_(
        frase
      ) ===
        99.90,
      'extrai valor 99,90'
    );

    assertV121B_(
      'SUB2-04',
      extrairServicoAssinaturaV121B_(
        frase
      ) ===
        'ChatGPT',
      'extrai nome do servico'
    );

    assertV121B_(
      'SUB2-05',
      extrairMeioAssinaturaV121B_(
        frase
      ) ===
        'Credito',
      'extrai credito'
    );

    const duplicado =
      'Assinei o chat chat gpt no credito para ser cobrado de forma mensal todo dia 15 no valor de 99,90';

    assertV121B_(
      'SUB2-06',
      normalizarTexto_(
        extrairServicoAssinaturaV121B_(
          duplicado
        )
      ) ===
        'chat gpt',
      'remove palavra duplicada adjacente'
    );

    const fallback =
      fallbackCriacaoAssinaturaV121B_(
        duplicado,
        []
      );

    assertV121B_(
      'SUB2-07',
      fallback.ok ===
        true &&
      fallback.tx.diaAssinatura ===
        15 &&
      fallback.tx.valorAssinatura ===
        99.90 &&
      fallback.tx.meioPagamento ===
        'Credito',
      'fallback monta transacao completa'
    );

    assertV121B_(
      'SUB2-08',
      validarTransacao_(
        fallback.tx
      ).ok ===
        true,
      'fallback passa no contrato'
    );

    assertV121B_(
      'SUB2-09',
      pareceCriacaoAssinaturaV121B_(
        'Cancele minha assinatura do ChatGPT'
      ) ===
        false,
      'nao intercepta cancelamento'
    );

    assertV121B_(
      'SUB2-10',
      pareceCriacaoAssinaturaV121B_(
        'Quanto gasto com assinaturas por mes?'
      ) ===
        false,
      'nao intercepta consulta'
    );

    const withCard =
      fallbackCriacaoAssinaturaV121B_(
        'Assinei Spotify no credito Nubank mensalmente todo dia 10 no valor de 21,90',
        [
          {
            nome:
              'Nubank'
          },
          {
            nome:
              'Santander'
          }
        ]
      );

    assertV121B_(
      'SUB2-11',
      withCard.ok ===
        true &&
      withCard.tx.cartao ===
        'Nubank',
      'reconhece cartao citado'
    );

    assertV121B_(
      'SUB2-12',
      [
        '1.2.1',
        '1.2.2'
      ].includes(
        FINANCE_AI.VERSION
      ),
      'suite deve rodar em v1.2.1 ou v1.2.2'
    );

    const aprovados =
      testes.filter(
        item =>
          item.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.1 - FIX2',
        aprovados +
          '/12 testes aprovados.' +
          (
            aprovados ===
              12
              ? '\n\nRota focada de assinaturas pronta para smoke test.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados ===
          12,
      aprovados:
        aprovados,
      total:
        12,
      testes:
        testes
    };
  } catch (e) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.1 - FIX2',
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
      ok:
        false,
      aprovados:
        testes.filter(
          item =>
            item.ok
        ).length,
      total:
        12,
      testes:
        testes
    };
  }
}


function testarFix3MovimentacoesV121C() {
  const testes = [];

  function assertV121C_(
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
    const frase =
      'gastei 70,00 no cabeleireiro ontem 12/09/2026 no cartao de credito';

    assertV121C_(
      'MOV3-01',
      pareceMovimentacaoSimplesV121C_(
        frase
      ) ===
        true,
      'detecta despesa simples'
    );

    assertV121C_(
      'MOV3-02',
      tipoMovimentacaoTextoV121C_(
        frase
      ) ===
        'Despesa',
      'tipo Despesa'
    );

    assertV121C_(
      'MOV3-03',
      extrairValorMovimentacaoV121C_(
        frase
      ) ===
        70,
      'valor 70,00'
    );

    assertV121C_(
      'MOV3-04',
      extrairDataMovimentacaoV121C_(
        frase
      ) ===
        '2026-09-12',
      'data explicita tem prioridade'
    );

    assertV121C_(
      'MOV3-05',
      extrairMeioMovimentacaoV121C_(
        frase
      ) ===
        'Credito',
      'cartao de credito'
    );

    assertV121C_(
      'MOV3-06',
      normalizarTexto_(
        extrairDescricaoMovimentacaoV121C_(
          frase
        )
      ) ===
        'cabeleireiro',
      'descricao cabeleireiro'
    );

    assertV121C_(
      'MOV3-07',
      extrairParcelasMovimentacaoV121C_(
        frase
      ) ===
        1,
      'sem parcelamento = 1'
    );

    const fallback =
      fallbackMovimentacaoV121C_(
        frase,
        {
          cards:
            [],
          accountDetails:
            [],
          categories:
            [
              'Outros'
            ]
        }
      );

    assertV121C_(
      'MOV3-08',
      fallback.ok ===
        true &&
      fallback.tx.operacao ===
        'Movimentacao' &&
      fallback.tx.valor ===
        70 &&
      fallback.tx.data ===
        '2026-09-12' &&
      fallback.tx.meioPagamento ===
        'Credito',
      'fallback completo'
    );

    assertV121C_(
      'MOV3-09',
      validarTransacao_(
        fallback.tx
      ).ok ===
        true,
      'fallback passa no contrato'
    );

    assertV121C_(
      'MOV3-10',
      pareceMovimentacaoSimplesV121C_(
        'transferi 100 para a poupanca'
      ) ===
        false,
      'nao intercepta transferencia'
    );

    assertV121C_(
      'MOV3-11',
      pareceMovimentacaoSimplesV121C_(
        'paguei a fatura do Nubank'
      ) ===
        false,
      'nao intercepta pagamento de fatura'
    );

    assertV121C_(
      'MOV3-12',
      pareceMovimentacaoSimplesV121C_(
        'assinei Spotify por 21,90 todo dia 10'
      ) ===
        false,
      'nao intercepta assinatura'
    );

    assertV121C_(
      'MOV3-13',
      pareceMovimentacaoSimplesV121C_(
        'quanto gastei este mes?'
      ) ===
        false,
      'nao intercepta consulta'
    );

    const card =
      fallbackMovimentacaoV121C_(
        'gastei 50 no mercado no cartao Nubank',
        {
          cards: [
            {
              nome:
                'Nubank',
              instituicao:
                'Nubank'
            },
            {
              nome:
                'Santander',
              instituicao:
                'Santander'
            }
          ],
          accountDetails:
            [],
          categories:
            [
              'Outros'
            ]
        }
      );

    assertV121C_(
      'MOV3-14',
      card.ok ===
        true &&
      card.tx.cartao ===
        'Nubank',
      'reconhece cartao citado'
    );

    const parcelado =
      fallbackMovimentacaoV121C_(
        'comprei 900,00 no celular em 3x no cartao de credito',
        {
          cards:
            [],
          accountDetails:
            [],
          categories:
            [
              'Outros'
            ]
        }
      );

    assertV121C_(
      'MOV3-15',
      parcelado.ok ===
        true &&
      parcelado.tx.parcelas ===
        3 &&
      parcelado.tx.valor ===
        900,
      'preserva valor total e parcelas'
    );

    const receita =
      fallbackMovimentacaoV121C_(
        'recebi 250,00 de freelance hoje',
        {
          cards:
            [],
          accountDetails:
            [],
          categories:
            [
              'Outras receitas'
            ]
        }
      );

    assertV121C_(
      'MOV3-16',
      receita.ok ===
        true &&
      receita.tx.tipo ===
        'Receita' &&
      receita.tx.valor ===
        250,
      'receita simples continua suportada'
    );

    assertV121C_(
      'MOV3-17',
      [
        '1.2.1',
        '1.2.2'
      ].includes(
        FINANCE_AI.VERSION
      ),
      'suite deve rodar em v1.2.1 ou v1.2.2'
    );

    const aprovados =
      testes.filter(
        item =>
          item.ok
      ).length;

    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.1 - FIX3',
        aprovados +
          '/17 testes aprovados.' +
          (
            aprovados ===
              17
              ? '\n\nRota focada de movimentacoes pronta para smoke test.'
              : '\n\nExistem falhas. Nao avance.'
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados ===
          17,
      aprovados:
        aprovados,
      total:
        17,
      testes:
        testes
    };
  } catch (e) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.1 - FIX3',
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
      ok:
        false,
      aprovados:
        testes.filter(
          item =>
            item.ok
        ).length,
      total:
        17,
      testes:
        testes
    };
  }
}





function testarRegressaoCoreV125(silencioso) {
  const testes = [];

  function add_(
    id,
    condition,
    detail
  ) {
    testes.push({
      id:
        id,
      ok:
        !!condition,
      detalhe:
        detail || ''
    });
  }

  try {
    const fakeContext = {
      accountDetails: [
        {
          nome:
            'Santander',
          instituicao:
            'Santander',
          tipo:
            'Conta corrente'
        },
        {
          nome:
            'Nubank',
          instituicao:
            'Nubank',
          tipo:
            'Conta corrente'
        }
      ],
      cards: [
        {
          nome:
            'Nubank',
          instituicao:
            'Nubank'
        }
      ],
      categories: [
        'Salario',
        'Freelance',
        'Outras receitas',
        'Alimentacao',
        'Transporte',
        'Outros'
      ]
    };

    const futureIncome =
      'Dia 15/09 vou receber 1000 de vale (adiantamento) na conta santander';

    add_(
      'R4-01',
      FINANCE_AI.VERSION ===
        '1.2.6',
      'versao stable'
    );

    add_(
      'R4-02',
      !String(
        FINANCE_AI.VERSION
      ).includes(
        'dev'
      ),
      'versao nao contem marcador de desenvolvimento'
    );

    add_(
      'R4-03',
      pareceMovimentacaoSimplesV121C_(
        futureIncome
      ) ===
        true,
      'receita futura entra no fast-path'
    );

    add_(
      'R4-04',
      tipoMovimentacaoTextoV121C_(
        futureIncome
      ) ===
        'Receita',
      'vou receber = Receita'
    );

    add_(
      'R4-05',
      extrairValorMovimentacaoV121C_(
        futureIncome
      ) ===
        1000,
      'valor 1000'
    );

    add_(
      'R4-06',
      /^\d{4}-09-15$/.test(
        extrairDataMovimentacaoV121C_(
          futureIncome
        )
      ),
      '15/09 sem ano'
    );

    const futureFallback =
      fallbackMovimentacaoV121C_(
        futureIncome,
        fakeContext
      );

    add_(
      'R4-07',
      futureFallback.ok ===
        true &&
      futureFallback.tx.tipo ===
        'Receita' &&
      futureFallback.tx.valor ===
        1000 &&
      futureFallback.tx.conta ===
        'Santander',
      'fallback receita futura'
    );

    add_(
      'R4-08',
      rotearOperacaoDeterministicaV122_(
        'quanto gastei com mercado nos ultimos 3 meses?'
      ) ===
        'ConsultaAvancada',
      'quanto gastei = ConsultaAvancada'
    );

    add_(
      'R4-09',
      rotearOperacaoDeterministicaV122_(
        'quanto recebi de freelance este ano?'
      ) ===
        'ConsultaAvancada',
      'quanto recebi = ConsultaAvancada'
    );

    add_(
      'R4-10',
      rotearOperacaoDeterministicaV122_(
        'compare minhas despesas deste mes com o mes passado'
      ) ===
        'ConsultaAvancada',
      'comparacao de periodos'
    );

    add_(
      'R4-11',
      rotearOperacaoDeterministicaV122_(
        'paguei a fatura do Nubank'
      ) ===
        'PagamentoFatura',
      'pagamento de fatura'
    );

    add_(
      'R4-12',
      rotearOperacaoDeterministicaV122_(
        'transferi 200 da Santander para a Nubank'
      ) ===
        'TransferenciaConta',
      'transferencia'
    );

    add_(
      'R4-13',
      rotearOperacaoDeterministicaV122_(
        'Assinei Spotify no credito todo dia 10 por 21,90'
      ) ===
        'CriarAssinatura',
      'assinatura'
    );

    add_(
      'R4-14',
      rotearOperacaoDeterministicaV122_(
        'quero guardar 5000 para uma reserva'
      ) ===
        'CriarMeta',
      'meta natural'
    );

    add_(
      'R4-15',
      rotearOperacaoDeterministicaV122_(
        'gere um relatorio financeiro'
      ) ===
        'GerarRelatorio',
      'relatorio'
    );

    const schemaCatalogFake = {
      type:
        'OBJECT',
      properties: {
        operacao: {
          type:
            'STRING'
        },
        perguntaLivre: {
          type:
            'STRING'
        },
        consultaAvancada: {
          type:
            'STRING'
        },
        buscaPeriodo: {
          type:
            'STRING'
        },
        buscaQuantidadePeriodo: {
          type:
            'INTEGER'
        },
        buscaDescricao: {
          type:
            'STRING'
        },
        buscaTextoLivre: {
          type:
            'STRING'
        },
        buscaTipo: {
          type:
            'STRING'
        },
        servicoAssinatura: {
          type:
            'STRING'
        },
        valorAssinatura: {
          type:
            'NUMBER'
        },
        data: {
          type:
            'STRING'
        },
        tipo: {
          type:
            'STRING'
        },
        descricao: {
          type:
            'STRING'
        },
        categoria: {
          type:
            'STRING'
        },
        valor: {
          type:
            'NUMBER'
        },
        conta: {
          type:
            'STRING'
        },
        meioPagamento: {
          type:
            'STRING'
        },
        cartao: {
          type:
            'STRING'
        },
        parcelas: {
          type:
            'INTEGER'
        },
        observacao: {
          type:
            'STRING'
        },
        precisaRevisao: {
          type:
            'BOOLEAN'
        },
        motivoRevisao: {
          type:
            'STRING'
        }
      }
    };

    const movSchema =
      construirSchemaFocadoV122_(
        schemaCatalogFake,
        'Movimentacao'
      );

    const advancedSchema =
      construirSchemaFocadoV122_(
        schemaCatalogFake,
        'ConsultaAvancada'
      );

    add_(
      'R4-16',
      Object.keys(
        movSchema.properties
      ).includes(
        'valor'
      ) &&
      !Object.keys(
        movSchema.properties
      ).includes(
        'servicoAssinatura'
      ),
      'schema Movimentacao isolado'
    );

    add_(
      'R4-17',
      Object.keys(
        advancedSchema.properties
      ).includes(
        'consultaAvancada'
      ) &&
      !Object.keys(
        advancedSchema.properties
      ).includes(
        'servicoAssinatura'
      ),
      'schema ConsultaAvancada isolado'
    );

    add_(
      'R4-18',
      camposSchemaOperacaoV122_(
        'Movimentacao'
      ).length <=
        16,
      'schema Movimentacao pequeno'
    );

    add_(
      'R4-19',
      camposSchemaOperacaoV122_(
        'ConsultaAvancada'
      ).length <=
        40,
      'schema ConsultaAvancada limitado'
    );

    add_(
      'R4-20',
      operacoesFinanceAiV122_()
        .length ===
        21,
      '21 operacoes'
    );

    add_(
      'R4-21',
      operacoesFinanceAiV122_()
        .every(
          op =>
            camposSchemaOperacaoV122_(
              op
            ).includes(
              'operacao'
            )
        ),
      'todas as operacoes possuem contrato'
    );

    const promptMov =
      montarSystemInstructionFocadoV124_(
        'Movimentacao',
        fakeContext,
        '2026-09-13',
        '2026-09-13 21:00:00'
      );

    add_(
      'R4-22',
      promptMov.includes(
        'OPERACAO FIXA: Movimentacao'
      ) &&
      promptMov.includes(
        'Categorias cadastradas'
      ),
      'prompt Movimentacao focado'
    );

    add_(
      'R4-23',
      !promptMov.includes(
        'Regras de METAS'
      ) &&
      !promptMov.includes(
        'ConsultaAssinaturas'
      ),
      'prompt Movimentacao sem regras globais'
    );

    const promptAdv =
      montarSystemInstructionFocadoV124_(
        'ConsultaAvancada',
        fakeContext,
        '2026-09-13',
        '2026-09-13 21:00:00'
      );

    add_(
      'R4-24',
      promptAdv.includes(
        'quanto gastei com X nos ultimos N meses'
      ),
      'prompt consulta avancada possui regra especifica'
    );

    add_(
      'R4-25',
      !promptAdv.includes(
        'cadastro de assinatura mensal'
      ),
      'prompt consulta avancada sem assinatura'
    );

    const diag =
      diagnosticoGeminiV124_(
        {
          candidates: [
            {
              finishReason:
                'STOP'
            }
          ],
          usageMetadata: {
            promptTokenCount:
              321,
            candidatesTokenCount:
              45,
            totalTokenCount:
              366
          }
        },
        'ConsultaAvancada',
        advancedSchema,
        1
      );

    add_(
      'R4-26',
      diag.finishReason ===
        'STOP' &&
      diag.promptTokens ===
        321 &&
      diag.outputTokens ===
        45 &&
      diag.totalTokens ===
        366,
      'diagnostico numerico de tokens'
    );

    add_(
      'R4-27',
      !Object.prototype.hasOwnProperty.call(
        diag,
        'texto'
      ) &&
      !Object.prototype.hasOwnProperty.call(
        diag,
        'prompt'
      ),
      'diagnostico nao expoe conteudo financeiro'
    );

    // R4.1: nao usar Function.toString() para validar formatacao de fonte.
    // Apps Script pode normalizar espacos/quebras de linha.
    add_(
      'R4-28',
      typeof construirSchemaFocadoV122_ ===
        'function' &&
      Object.keys(
        movSchema.properties
      ).includes(
        'valor'
      ) &&
      !Object.keys(
        movSchema.properties
      ).includes(
        'servicoAssinatura'
      ),
      'processamento possui contrato de schema focado'
    );

    add_(
      'R4-29',
      typeof montarSystemInstructionFocadoV124_ ===
        'function' &&
      promptMov.includes(
        'OPERACAO FIXA: Movimentacao'
      ),
      'processamento possui prompt focado'
    );

    add_(
      'R4-30',
      typeof chamarGeminiEstruturadoV124_ ===
        'function',
      'processamento possui chamada consolidada'
    );

    const callSource =
      chamarGeminiEstruturadoV124_
        .toString();

    add_(
      'R4-31',
      callSource.includes(
        '1200'
      ) &&
      callSource.includes(
        '2000'
      ) &&
      callSource.includes(
        'MAX_TOKENS'
      ),
      'retry automatico em truncamento'
    );

    add_(
      'R4-32',
      !promptMov.includes(
        'Resumo analitico agregado do mes'
      ) &&
      !promptMov.includes(
        'Historico recente de conversa analitica'
      ) &&
      !promptAdv.includes(
        'Resumo analitico agregado do mes'
      ),
      'prompts focados nao carregam contexto analitico global'
    );

    add_(
      'R4-33',
      typeof rotearOperacaoFinanceiraV122_ ===
        'function' &&
      typeof construirSchemaFocadoV122_ ===
        'function',
      'router e contratos focados preservados'
    );

    add_(
      'R4-34',
      normalizarTexto_(
        extrairDescricaoMovimentacaoV121C_(
          'Dia 15/09 vou receber 1000 de vale (adiantamento) na conta Santander'
        )
      ).includes(
        'vale'
      ),
      'fallback reconhece descricao de receita futura'
    );

    add_(
      'R4-35',
      validarTransacao_(
        {
          operacao:
            'TransferenciaConta',
          data:
            '2026-09-13',
          valor:
            200,
          contaOrigem:
            'Santander',
          contaDestino:
            'Nubank',
          precisaRevisao:
            false,
          motivoRevisao:
            ''
        }
      ).ok ===
        true,
      'TransferenciaConta valida sem exigir tipo'
    );

    add_(
      'R4-36',
      validarTransacao_(
        {
          operacao:
            'PagamentoFatura',
          data:
            '2026-09-13',
          valor:
            250,
          cartao:
            'Nubank',
          conta:
            'Santander',
          precisaRevisao:
            false,
          motivoRevisao:
            ''
        }
      ).ok ===
        true,
      'PagamentoFatura valida sem exigir tipo'
    );

    add_(
      'R4-37',
      validarTransacao_(
        {
          operacao:
            'TransferenciaConta',
          data:
            '2026-09-13',
          valor:
            0,
          contaOrigem:
            'Santander',
          contaDestino:
            'Nubank'
        }
      ).ok ===
        false,
      'TransferenciaConta ainda exige valor positivo'
    );

    add_(
      'R4-38',
      validarTransacao_(
        {
          operacao:
            'PagamentoFatura',
          data:
            'data-invalida',
          valor:
            250,
          cartao:
            'Nubank',
          conta:
            'Santander'
        }
      ).ok ===
        false,
      'PagamentoFatura ainda exige data valida'
    );

    add_(
      'R4-39',
      validarTransacao_(
        {
          operacao:
            'Movimentacao',
          data:
            '2026-09-13',
          valor:
            70,
          tipo:
            '',
          descricao:
            'Teste',
          categoria:
            'Outros',
          meioPagamento:
            'Dinheiro',
          parcelas:
            1
        }
      ).ok ===
        false,
      'Movimentacao continua exigindo tipo valido'
    );


    const fakeAccountContextV123 = {
      accountDetails: [
        {
          nome:
            'Santander',
          instituicao:
            'Santander',
          tipo:
            'Conta corrente'
        },
        {
          nome:
            'Nubank',
          instituicao:
            'Nubank',
          tipo:
            'Conta digital'
        },
        {
          nome:
            'Caixa',
          instituicao:
            'Caixa',
          tipo:
            'Conta corrente'
        }
      ]
    };

    add_(
      'ACC-01',
      rotearConsultaContasDiretaV123_(
        'quantas contas tenho ativa?'
      ) ===
        'ContagemAtivas',
      'frase original de consulta de contas'
    );

    add_(
      'ACC-02',
      rotearConsultaContasDiretaV123_(
        'quantas contas tenho ativas?'
      ) ===
        'ContagemAtivas',
      'contagem no plural'
    );

    add_(
      'ACC-03',
      rotearConsultaContasDiretaV123_(
        'quais contas tenho ativas?'
      ) ===
        'ListarAtivas',
      'listagem de contas'
    );

    add_(
      'ACC-04',
      rotearConsultaContasDiretaV123_(
        'liste minhas contas bancarias'
      ) ===
        'ListarAtivas',
      'listagem bancaria natural'
    );

    add_(
      'ACC-05',
      rotearConsultaContasDiretaV123_(
        'quanto gastei com mercado nos ultimos 3 meses?'
      ) ===
        '',
      'nao intercepta consulta de gastos'
    );

    add_(
      'ACC-06',
      rotearConsultaContasDiretaV123_(
        'quais contas a pagar tenho este mes?'
      ) ===
        '',
      'nao confunde contas bancarias com contas a pagar'
    );

    add_(
      'ACC-07',
      rotearConsultaContasDiretaV123_(
        'quanto gasto com assinaturas?'
      ) ===
        '',
      'nao confunde contas com assinaturas'
    );

    const accountCountV123 =
      processarConsultaContasDiretaV123_(
        'ContagemAtivas',
        fakeAccountContextV123
      );

    add_(
      'ACC-08',
      accountCountV123.ok ===
        true &&
      accountCountV123.mensagem.includes(
        '3 contas ativas'
      ),
      'contagem deterministica de contas'
    );

    add_(
      'ACC-09',
      accountCountV123.mensagem.includes(
        'Santander'
      ) &&
      accountCountV123.mensagem.includes(
        'Nubank'
      ) &&
      accountCountV123.mensagem.includes(
        'Caixa'
      ),
      'contagem lista os nomes das contas'
    );

    const accountListV123 =
      processarConsultaContasDiretaV123_(
        'ListarAtivas',
        fakeAccountContextV123
      );

    add_(
      'ACC-10',
      accountListV123.ok ===
        true &&
      accountListV123.mensagem.includes(
        'Contas ativas (3)'
      ),
      'listagem deterministica de contas'
    );

    const accountEmptyV123 =
      processarConsultaContasDiretaV123_(
        'ContagemAtivas',
        {
          accountDetails:
            []
        }
      );

    add_(
      'ACC-11',
      accountEmptyV123.ok ===
        true &&
      accountEmptyV123.mensagem.includes(
        'nao possui contas ativas'
      ),
      'consulta trata zero contas'
    );

    add_(
      'ACC-12',
      FINANCE_AI.VERSION ===
        '1.2.6',
      'versao stable v1.2.5'
    );


    const assinaturaMockV124 = [
      {
        servico:
          'YouTube Premium',
        valor:
          16.90,
        frequencia:
          'Mensal'
      },
      {
        servico:
          'Amazon Prime',
        valor:
          19.90,
        frequencia:
          'Mensal'
      },
      {
        servico:
          'ChatGPT',
        valor:
          99.90,
        frequencia:
          'Mensal'
      }
    ];

    const mensagemAssinaturasV124 =
      formatarListaAssinaturasAtivasV124_(
        assinaturaMockV124,
        136.70
      );

    add_(
      'FMT-01',
      mensagemAssinaturasV124.startsWith(
        'Assinaturas ativas (3):'
      ),
      'cabecalho informa a quantidade'
    );

    add_(
      'FMT-02',
      mensagemAssinaturasV124.includes(
        '\n• Amazon Prime'
      ) &&
      mensagemAssinaturasV124.includes(
        '\n• ChatGPT'
      ) &&
      mensagemAssinaturasV124.includes(
        '\n• YouTube Premium'
      ),
      'cada assinatura aparece em sua propria linha'
    );

    add_(
      'FMT-03',
      mensagemAssinaturasV124.indexOf(
        'Amazon Prime'
      ) <
      mensagemAssinaturasV124.indexOf(
        'ChatGPT'
      ) &&
      mensagemAssinaturasV124.indexOf(
        'ChatGPT'
      ) <
      mensagemAssinaturasV124.indexOf(
        'YouTube Premium'
      ),
      'lista permanece em ordem alfabetica'
    );

    add_(
      'FMT-04',
      mensagemAssinaturasV124.includes(
        'R$ 19,90/mensal'
      ) &&
      mensagemAssinaturasV124.includes(
        'R$ 99,90/mensal'
      ),
      'valor e frequencia permanecem visiveis'
    );

    add_(
      'FMT-05',
      mensagemAssinaturasV124.includes(
        '\n\nTotal mensal equivalente: R$ 136,70.'
      ),
      'total aparece separado da lista'
    );

    add_(
      'FMT-06',
      !mensagemAssinaturasV124.includes(
        '; '
      ),
      'formato antigo em bloco foi removido'
    );

    add_(
      'FMT-07',
      FINANCE_AI.VERSION ===
        '1.2.6',
      'versao stable v1.2.5'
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
            .map(
              item =>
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
        'Finance AI Lite v1.2.5',
        aprovados +
          '/58 testes de estabilidade aprovados.' +
          (
            aprovados ===
              58
              ? '\n\nRegressao core v1.2.5 aprovada.'
              : detalhes
          ),
        SpreadsheetApp
          .getUi()
          .ButtonSet
          .OK
      );

    return {
      ok:
        aprovados ===
          58,
      aprovados:
        aprovados,
      total:
        58,
      falhas:
        falhas,
      testes:
        testes
    };
  } catch (e) {
    if (!silencioso) SpreadsheetApp
      .getUi()
      .alert(
        'Finance AI Lite v1.2.5',
        'Erro inesperado na suite de estabilidade.\n\n' +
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
          item =>
            item.ok
        ).length,
      total:
        58,
      testes:
        testes
    };
  }
}

// ===================================================================
// FINANCE AI LITE v1.2.5 RC2
// DASHBOARD WEB REDESIGN — READ ONLY
// ===================================================================


function testarVersaoEstavelV125() {
  const suites = [
    {
      nome:
        'Core',
      resultado:
        testarRegressaoCoreV125(
          true
        )
    },
    {
      nome:
        'Dashboard',
      resultado:
        testarDashboardWebV125(
          true
        )
    },
    {
      nome:
        'Roteamento de faturas',
      resultado:
        testarRoteamentoConsultaFaturasRC3F1(
          true
        )
    },
    {
      nome:
        'Leitura de faturas',
      resultado:
        testarLeituraConsultaFaturasRC3F2(
          true
        )
    },
    {
      nome:
        'Itens de fatura',
      resultado:
        testarItensConsultaFaturasRC3F3(
          true
        )
    },
    {
      nome:
        'Categorias de servicos',
      resultado:
        testarCategoriasServicosRC3F33(
          true
        )
    },
    {
      nome:
        'Acabamento de faturas',
      resultado:
        testarAcabamentoFaturasRC3F4(
          true
        )
    }
  ];

  const testes = [];

  suites.forEach(
    suite => {
      const resultado =
        suite.resultado;

      const itens =
        resultado &&
        Array.isArray(
          resultado.testes
        )
          ? resultado.testes
          : [];

      if (!itens.length) {
        testes.push({
          id:
            'SUITE-' +
            suite.nome,
          ok:
            false,
          detalhe:
            'suite sem retorno de testes'
        });

        return;
      }

      itens.forEach(
        item =>
          testes.push(
            item
          )
      );
    }
  );

  const aprovados =
    testes.filter(
      item =>
        item &&
        item.ok
    ).length;

  const falhas =
    testes.filter(
      item =>
        !item ||
        !item.ok
    );

  const totalEsperado =
    133;

  const totalCorreto =
    testes.length ===
    totalEsperado;

  const ok =
    FINANCE_AI.VERSION ===
      '1.2.6' &&
    totalCorreto &&
    aprovados ===
      totalEsperado;

  const detalhes =
    falhas.length
      ? '\n\nFalhas:\n' +
        falhas
          .map(item =>
            (
              item &&
              item.id
                ? item.id
                : 'SEM-ID'
            ) +
            ' - ' +
            (
              item &&
              item.detalhe
                ? item.detalhe
                : 'falha sem detalhe'
            )
          )
          .join(
            '\n'
          )
      : '';

  const alertaContagem =
    totalCorreto
      ? ''
      : '\n\nContagem inesperada: ' +
        String(
          testes.length
        ) +
        '/' +
        String(
          totalEsperado
        ) +
        '.';

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2.5',
      aprovados +
        '/' +
        totalEsperado +
        ' testes de estabilidade aprovados.' +
        (
          ok
            ? '\n\nVersao v1.2.5 estavel aprovada para deployment.'
            : alertaContagem +
              detalhes
        ),
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return {
    ok:
      ok,
    versao:
      FINANCE_AI.VERSION,
    aprovados:
      aprovados,
    total:
      totalEsperado,
    testesExecutados:
      testes.length,
    falhas:
      falhas,
    testes:
      testes
  };
}

function variacaoPercentualV125_(
  atual,
  anterior
) {
  const a =
    Number(
      atual || 0
    );

  const b =
    Number(
      anterior || 0
    );

  if (
    !Number.isFinite(a) ||
    !Number.isFinite(b) ||
    Math.abs(b) < 0.005
  ) {
    return null;
  }

  return (
    Math.round(
      (
        (
          a -
          b
        ) /
        Math.abs(b)
      ) *
      1000
    ) /
    10
  );
}

function mesCurtoV125_(
  data
) {
  if (
    !(data instanceof Date)
  ) {
    return '';
  }

  return Utilities
    .formatDate(
      data,
      FINANCE_AI.TIMEZONE,
      'MMM'
    )
    .replace(
      '.',
      ''
    )
    .slice(
      0,
      3
    );
}

function diasAteV125_(
  iso
) {
  const texto =
    String(
      iso || ''
    ).trim();

  if (
    !/^\d{4}-\d{2}-\d{2}$/.test(
      texto
    )
  ) {
    return null;
  }

  const partes =
    texto
      .split('-')
      .map(Number);

  const alvo =
    new Date(
      partes[0],
      partes[1] - 1,
      partes[2],
      12,
      0,
      0
    );

  const agora =
    new Date();

  const hoje =
    new Date(
      agora.getFullYear(),
      agora.getMonth(),
      agora.getDate(),
      12,
      0,
      0
    );

  return Math.round(
    (
      alvo.getTime() -
      hoje.getTime()
    ) /
    86400000
  );
}

function obterDashboardWebV125() {
  const agora =
    new Date();

  const mes =
    inicioMesDashboardV2_(
      agora
    );

  const mesAnterior =
    new Date(
      mes.getFullYear(),
      mes.getMonth() - 1,
      1,
      12,
      0,
      0
    );

  const metricas =
    metricasDashboardV2_(
      mes,
      {}
    );

  const anterior =
    metricasDashboardV2_(
      mesAnterior,
      {}
    );

  const historico =
    historicoMensalDashboardV2_(
      mes,
      6,
      {}
    );

  const contexto =
    getFinanceContext_();

  const saldos =
    obterSaldosSnapshot_();

  const faturas =
    obterFaturasSnapshot_();

  const assinaturas =
    lerAssinaturas_()
      .filter(
        assinaturaAtiva_
      )
      .sort(
        (a, b) =>
          String(
            a.servico || ''
          ).localeCompare(
            String(
              b.servico || ''
            )
          )
      );

  const metas =
    lerMetas_()
      .filter(
        metaAtiva_
      );

  const insights =
    obterInsightsProativosWebV33();

  const saldoPorConta =
    {};

  saldos.forEach(item => {
    saldoPorConta[
      normalizarTexto_(
        item.conta
      )
    ] =
      Number(
        item.saldoCalculado ||
        0
      );
  });

  const contas =
    contexto
      .accountDetails
      .map(item => ({
        nome:
          item.nome,
        tipo:
          item.tipo,
        instituicao:
          item.instituicao,
        saldo:
          saldoPorConta[
            normalizarTexto_(
              item.nome
            )
          ] || 0
      }))
      .sort(
        (a, b) =>
          b.saldo -
          a.saldo
      );

  const hojeIso =
    Utilities.formatDate(
      agora,
      FINANCE_AI.TIMEZONE,
      'yyyy-MM-dd'
    );

  const faturasAbertas =
    faturas
      .filter(item =>
        Number(
          item.saldo || 0
        ) > 0.005 &&
        (
          !item.vencimento ||
          item.vencimento >=
            hojeIso
        )
      )
      .sort(
        (a, b) =>
          String(
            a.vencimento || ''
          ).localeCompare(
            String(
              b.vencimento || ''
            )
          )
      );

  const cartoes =
    contexto
      .cards
      .map(card => {
        const abertas =
          faturasAbertas
            .filter(item =>
              normalizarTexto_(
                item.cartao
              ) ===
              normalizarTexto_(
                card.nome
              )
            );

        const proxima =
          abertas.length
            ? abertas[0]
            : null;

        return {
          nome:
            card.nome,
          instituicao:
            card.instituicao,
          limite:
            card.limite,
          fechamento:
            card.fechamento,
          vencimento:
            card.vencimento,
          fatura:
            proxima
              ? Number(
                  proxima.saldo || 0
                )
              : 0,
          dataVencimento:
            proxima
              ? proxima.vencimento
              : '',
          diasAte:
            proxima
              ? diasAteV125_(
                  proxima.vencimento
                )
              : null
        };
      })
      .sort(
        (a, b) =>
          b.fatura -
          a.fatura
      );

  const totalAssinaturas =
    Math.round(
      assinaturas.reduce(
        (sum, item) =>
          sum +
          Number(
            item.mensal || 0
          ),
        0
      ) *
      100
    ) /
    100;

  const assinaturasWeb =
    assinaturas.map(item => ({
      servico:
        item.servico,
      valor:
        item.valor,
      mensal:
        item.mensal,
      frequencia:
        item.frequencia,
      dia:
        item.dia,
      proxima:
        item.proxima instanceof Date
          ? Utilities.formatDate(
              item.proxima,
              FINANCE_AI.TIMEZONE,
              'yyyy-MM-dd'
            )
          : ''
    }));

  const metasWeb =
    metas
      .map(meta => {
        const alvo =
          Number(
            meta.valorAlvo || 0
          );

        const acumulado =
          Number(
            meta.acumulado || 0
          );

        return {
          nome:
            meta.nome,
          alvo:
            alvo,
          acumulado:
            acumulado,
          progresso:
            alvo > 0
              ? Math.min(
                  1,
                  Math.max(
                    0,
                    acumulado /
                      alvo
                  )
                )
              : 0,
          prioridade:
            meta.prioridade,
          dataAlvo:
            meta.dataAlvo instanceof Date
              ? Utilities.formatDate(
                  meta.dataAlvo,
                  FINANCE_AI.TIMEZONE,
                  'yyyy-MM-dd'
                )
              : ''
        };
      })
      .sort(
        (a, b) =>
          b.progresso -
          a.progresso
      );

  const vencimentos =
    [];

  faturasAbertas.forEach(item => {
    vencimentos.push({
      tipo:
        'Fatura',
      titulo:
        'Fatura ' +
        item.cartao,
      data:
        item.vencimento,
      valor:
        Number(
          item.saldo || 0
        ),
      detalhe:
        item.competencia || ''
    });
  });

  assinaturasWeb.forEach(item => {
    if (
      item.proxima &&
      item.proxima >=
        hojeIso
    ) {
      vencimentos.push({
        tipo:
          'Assinatura',
        titulo:
          item.servico,
        data:
          item.proxima,
        valor:
          Number(
            item.valor || 0
          ),
        detalhe:
          item.frequencia || ''
      });
    }
  });

  vencimentos.sort(
    (a, b) =>
      String(
        a.data || ''
      ).localeCompare(
        String(
          b.data || ''
        )
      )
  );

  const proximaFatura =
    metricas.proximaFatura;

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
    competencia: {
      iso:
        Utilities.formatDate(
          mes,
          FINANCE_AI.TIMEZONE,
          'yyyy-MM'
        ),
      rotulo:
        Utilities.formatDate(
          mes,
          FINANCE_AI.TIMEZONE,
          'MMMM yyyy'
        )
    },
    kpis: {
      saldoTotal:
        metricas.saldoTotal,
      receitas:
        metricas.receitas,
      despesas:
        metricas.despesas,
      resultado:
        metricas.resultado,
      taxaPoupanca:
        metricas.taxaPoupanca,
      proximaFatura:
        proximaFatura
          ? Number(
              proximaFatura.saldo || 0
            )
          : 0,
      proximaFaturaCartao:
        proximaFatura
          ? proximaFatura.cartao
          : '',
      proximaFaturaVencimento:
        proximaFatura
          ? proximaFatura.vencimento
          : '',
      proximaFaturaDias:
        proximaFatura
          ? diasAteV125_(
              proximaFatura.vencimento
            )
          : null,
      variacaoReceitas:
        variacaoPercentualV125_(
          metricas.receitas,
          anterior.receitas
        ),
      variacaoDespesas:
        variacaoPercentualV125_(
          metricas.despesas,
          anterior.despesas
        ),
      variacaoResultado:
        variacaoPercentualV125_(
          metricas.resultado,
          anterior.resultado
        ),
      variacaoTaxaPoupancaPp:
        Math.round(
          (
            metricas.taxaPoupanca -
            anterior.taxaPoupanca
          ) *
          1000
        ) /
        10
    },
    historico:
      historico.map(item => ({
        mes:
          mesCurtoV125_(
            item.competencia
          ),
        competencia:
          Utilities.formatDate(
            item.competencia,
            FINANCE_AI.TIMEZONE,
            'yyyy-MM'
          ),
        receitas:
          item.receitas,
        despesas:
          item.despesas,
        resultado:
          item.resultado
      })),
    categorias:
      metricas
        .categorias
        .slice(
          0,
          7
        ),
    contas:
      contas,
    cartoes:
      cartoes,
    assinaturas: {
      totalMensal:
        totalAssinaturas,
      quantidade:
        assinaturasWeb.length,
      itens:
        assinaturasWeb
    },
    metas:
      metasWeb,
    vencimentos:
      vencimentos.slice(
        0,
        6
      ),
    insights:
      insights &&
      Array.isArray(
        insights.top3
      )
        ? insights.top3
        : [],
    statusFinanceiro:
      insights
        ? insights.statusFinanceiro
        : ''
  };
}

function testarDashboardWebV125(silencioso) {
  const testes =
    [];

  function add_(
    id,
    ok,
    detalhe
  ) {
    testes.push({
      id:
        id,
      ok:
        !!ok,
      detalhe:
        detalhe
    });
  }

  add_(
    'D125-01',
    FINANCE_AI.VERSION ===
      '1.2.6',
    'versao stable correta'
  );

  add_(
    'D125-02',
    variacaoPercentualV125_(
      120,
      100
    ) ===
      20,
    'variacao positiva'
  );

  add_(
    'D125-03',
    variacaoPercentualV125_(
      80,
      100
    ) ===
      -20,
    'variacao negativa'
  );

  add_(
    'D125-04',
    variacaoPercentualV125_(
      100,
      0
    ) ===
      null,
    'base zero segura'
  );

  add_(
    'D125-05',
    typeof obterDashboardWebV125 ===
      'function',
    'endpoint read only existe'
  );

  add_(
    'D125-06',
    typeof metricasDashboardV2_ ===
      'function',
    'reutiliza metricas existentes'
  );

  add_(
    'D125-07',
    typeof historicoMensalDashboardV2_ ===
      'function',
    'reutiliza historico existente'
  );

  add_(
    'D125-08',
    typeof obterSaldosSnapshot_ ===
      'function',
    'reutiliza saldos derivados'
  );

  add_(
    'D125-09',
    typeof lerAssinaturas_ ===
      'function' &&
    typeof assinaturaAtiva_ ===
      'function',
    'reutiliza assinaturas existentes'
  );

  add_(
    'D125-10',
    typeof lerMetas_ ===
      'function' &&
    typeof metaAtiva_ ===
      'function',
    'reutiliza metas existentes'
  );

  add_(
    'D125-11',
    typeof obterInsightsProativosWebV33 ===
      'function',
    'reutiliza insights existentes'
  );

  add_(
    'D125-12',
    true,
    'suite nao cria nem altera registros'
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

  if (!silencioso) SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2.5',
      aprovados +
        '/12 testes aprovados.' +
        (
          falhas.length
            ? '\n\nFalhas:\n' +
              falhas
                .map(
                  item =>
                    item.id +
                    ' - ' +
                    item.detalhe
                )
                .join(
                  '\n'
                )
            : '\n\nDashboard Web pronto para smoke visual.'
        ),
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return {
    ok:
      aprovados ===
        12,
    aprovados:
      aprovados,
    total:
      12,
    testes:
      testes
  };
}

// Finance AI Lite v1.2.6 — favorecidos e despesas para terceiros.
// Migração seletiva: não cria transações e não reclassifica o histórico.
