function atualizarDashboardV2_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.DASHBOARD
    );

  const mesAntes =
    mesReferenciaDashboardV2_(
      sheet
    );

  const filtrosAntes =
    lerFiltrosDashboardV23_(
      sheet
    );

  const tituloAtual =
    normalizarTexto_(
      sheet
        .getRange('A1')
        .getDisplayValue()
    );

  if (
    !tituloAtual.includes(
      'dashboard v2'
    )
  ) {
    configurarDashboardV2_(
      sheet,
      mesAntes,
      filtrosAntes
    );
  }

  const mes =
    mesReferenciaDashboardV2_(
      sheet
    );

  // Limpa somente as áreas dinâmicas, preservando título e mês.
  sheet
    .getRange(
      'A5:L90'
    )
    .clearContent()
    .clearFormat();

  // As mesclagens dos cards precisam ser refeitas.
  sheet
    .getRange(
      'A5:L7'
    )
    .breakApart();

  sheet
    .getRange(
      'A10:L39'
    )
    .breakApart();

  configurarDashboardV2_(
    sheet,
    mes,
    filtrosAntes
  );

  const filtros =
    lerFiltrosDashboardV23_(
      sheet
    );

  const metricas =
    metricasDashboardV2_(
      mes,
      filtros
    );

  escreverDashboardV2_(
    sheet,
    metricas,
    filtros
  );

  aplicarAcabamentoVisualDashboardV24_(
    sheet,
    metricas,
    filtros
  );

  escreverInsightsProativosDashboardV33_(
    sheet
  );

  const quantidadeGraficos =
    criarGraficosDashboardV2_(
      sheet
    );

  SpreadsheetApp.flush();

  return {
    ok: true,
    versao:
      FINANCE_AI.VERSION,
    mes:
      dataIsoDashboardV2_(
        metricas.mesReferencia
      ),
    receitas:
      metricas.receitas,
    despesas:
      metricas.despesas,
    resultado:
      metricas.resultado,
    taxaPoupanca:
      metricas.taxaPoupanca,
    saldoTotal:
      metricas.saldoTotal,
    filtros:
      metricas.filtros,
    detalhes:
      metricas.transacoes.length,
    graficos:
      quantidadeGraficos
  };
}

function atualizarDashboardV2() {
  const result =
    atualizarDashboardV2_();

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2 - Dashboard v2',
      'Dashboard atualizado com sucesso.\n\n' +
        'Mes: ' +
        result.mes +
        '\nGraficos: ' +
        result.graficos,
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return result;
}

function configurarDashboard_(sheet) {
  const mesExistente =
    mesReferenciaDashboardV2_(
      sheet
    );

  const filtrosExistentes =
    lerFiltrosDashboardV23_(
      sheet
    );

  configurarDashboardV2_(
    sheet,
    mesExistente,
    filtrosExistentes
  );
}

function testarGeminiAPI() {
  const apiKey = getApiKey_();

  const url =
    'https://generativelanguage.googleapis.com/v1beta/models/' +
    encodeURIComponent(FINANCE_AI.MODEL) +
    ':generateContent';

  const payload = {
    contents: [
      {
        parts: [
          {
            text: 'Responda apenas com OK.'
          }
        ]
      }
    ],
    generationConfig: {
      temperature: 0,
      maxOutputTokens: 10
    }
  };

  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-goog-api-key': apiKey
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();

  if (status < 200 || status >= 300) {
    throw new Error(
      'Gemini API retornou HTTP ' +
      status +
      ': ' +
      response.getContentText()
    );
  }

  SpreadsheetApp.getUi().alert('Gemini API funcionando.');
}


// ===================================================================
// FINANCE AI LITE v1.2 - FIX FASE 5.3
// Protecao do interpretador JSON + atalhos deterministicos de Insights.
// ===================================================================

function rotearConsultaInsightDiretaV53_(
  texto
) {
  const normalized =
    normalizarTexto_(
      texto || ''
    );

  if (!normalized) {
    return '';
  }

  const groups = [
    {
      tipo:
        'GastosAcimaNormal',
      termos: [
        'onde estou gastando mais que o normal',
        'onde estou gastando acima do normal',
        'tem algum gasto fora do padrao',
        'quais gastos estao fora do padrao',
        'gastos fora do normal'
      ]
    },
    {
      tipo:
        'MaiorAlerta',
      termos: [
        'qual e meu maior alerta agora',
        'qual meu maior alerta agora',
        'com o que devo me preocupar',
        'qual e o maior alerta',
        'qual meu maior alerta'
      ]
    },
    {
      tipo:
        'MudancasMes',
      termos: [
        'o que mudou em relacao ao mes passado',
        'o que mudou comparado ao mes passado',
        'o que piorou em relacao ao mes passado',
        'o que melhorou em relacao ao mes passado'
      ]
    },
    {
      tipo:
        'Economia',
      termos: [
        'onde posso economizar',
        'onde da para cortar gastos',
        'onde posso cortar gastos',
        'o que devo reduzir',
        'como posso reduzir meus gastos'
      ]
    },
    {
      tipo:
        'Positivos',
      termos: [
        'o que esta indo bem nas minhas financas',
        'o que esta indo bem',
        'quais sinais positivos',
        'o que melhorou nas minhas financas'
      ]
    },
    {
      tipo:
        'Resumo',
      termos: [
        'quais sao meus principais insights',
        'me de um resumo dos meus insights',
        'resumo dos insights',
        'quais meus insights'
      ]
    }
  ];

  for (
    let i = 0;
    i < groups.length;
    i++
  ) {
    if (
      groups[i].termos.some(
        termo =>
          normalized.includes(
            normalizarTexto_(
              termo
            )
          )
      )
    ) {
      return groups[i].tipo;
    }
  }

  return '';
}

function parseJsonEstruturadoV53_(
  jsonText
) {
  let text =
    String(
      jsonText || ''
    ).trim();

  if (!text) {
    return {
      ok: false,
      erro:
        'Resposta estruturada vazia.'
    };
  }

  text =
    text
      .replace(
        /^```(?:json)?\s*/i,
        ''
      )
      .replace(
        /\s*```$/,
        ''
      )
      .trim();

  try {
    return {
      ok: true,
      valor:
        JSON.parse(
          text
        )
    };
  } catch (firstError) {
    const firstBrace =
      text.indexOf(
        '{'
      );

    const lastBrace =
      text.lastIndexOf(
        '}'
      );

    if (
      firstBrace >= 0 &&
      lastBrace >
        firstBrace
    ) {
      const candidate =
        text.slice(
          firstBrace,
          lastBrace + 1
        );

      try {
        return {
          ok: true,
          valor:
            JSON.parse(
              candidate
            )
        };
      } catch (secondError) {
        // Cai no retorno de erro abaixo.
      }
    }

    return {
      ok: false,
      erro:
        String(
          firstError &&
          firstError.message
            ? firstError.message
            : firstError
        ),
      trecho:
        text.slice(
          0,
          500
        )
    };
  }
}



// ===================================================================
// FINANCE AI LITE v1.2.1 - FIX2 ASSINATURAS
// Evita que CriarAssinatura atravesse o schema global gigante.
// Fluxo:
// 1) detecta intencao explicita de assinatura;
// 2) usa schema Gemini focado e pequeno;
// 3) se necessario, recupera campos basicos deterministicamente;
// 4) somente pedidos ambiguos continuam para o interpretador global.
// ===================================================================

function pareceCriacaoAssinaturaV121B_(
  texto
) {
  const normalized =
    normalizarTexto_(
      texto || ''
    );

  if (!normalized) {
    return false;
  }

  if (
    /\b(cancel|paus|reativ|alter|mud|troqu)\w*\b/.test(
      normalized
    )
  ) {
    return false;
  }

  const explicitCreate =
    /\b(assinei|assino|assinar|cadastre|cadastrar|adicione|adicionar)\b/.test(
      normalized
    ) ||
    /\b(?:nova|criar|cadastro)\s+assinatura\b/.test(
      normalized
    );

  const subscriptionLanguage =
    /\bassinatura\b/.test(
      normalized
    ) ||
    /\bassinei\b/.test(
      normalized
    ) ||
    /\bassino\b/.test(
      normalized
    );

  const recurrenceLanguage =
    /\bmensal(?:mente)?\b/.test(
      normalized
    ) ||
    /\bpor\s+mes\b/.test(
      normalized
    ) ||
    /\btodo\s+dia\s+\d{1,2}\b/.test(
      normalized
    ) ||
    /\bcobrad[oa]\b.*\bdia\s+\d{1,2}\b/.test(
      normalized
    );

  return (
    explicitCreate &&
    subscriptionLanguage &&
    recurrenceLanguage
  );
}

function valorTextoAssinaturaV121B_(
  raw
) {
  let text =
    String(
      raw || ''
    )
      .trim()
      .replace(
        /\s/g,
        ''
      );

  if (!text) {
    return null;
  }

  if (
    text.includes(
      ','
    )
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
  }

  const value =
    Number(
      text
    );

  return (
    Number.isFinite(
      value
    ) &&
    value > 0
  )
    ? value
    : null;
}

function extrairValorAssinaturaV121B_(
  texto
) {
  const raw =
    String(
      texto || ''
    );

  const patterns = [
    /\bvalor\s+(?:de\s+)?(?:r\$\s*)?(\d+(?:\.\d{3})*(?:,\d{1,2})?|\d+(?:\.\d{1,2})?)/i,
    /r\$\s*(\d+(?:\.\d{3})*(?:,\d{1,2})?|\d+(?:\.\d{1,2})?)/i,
    /\bpor\s+(?:r\$\s*)?(\d+[,.]\d{1,2})\b/i
  ];

  for (
    let i = 0;
    i < patterns.length;
    i += 1
  ) {
    const match =
      raw.match(
        patterns[i]
      );

    if (!match) {
      continue;
    }

    const value =
      valorTextoAssinaturaV121B_(
        match[1]
      );

    if (
      value !==
        null
    ) {
      return value;
    }
  }

  return null;
}

function limparServicoAssinaturaV121B_(
  value
) {
  let text =
    String(
      value || ''
    )
      .trim()
      .replace(
        /^[\s\-:;,]+|[\s\-:;,]+$/g,
        ''
      )
      .replace(
        /^(?:o|a|um|uma)\s+/i,
        ''
      )
      .replace(
        /\s+/g,
        ' '
      );

  if (!text) {
    return '';
  }

  const words =
    text.split(
      ' '
    );

  const clean = [];

  words.forEach(
    word => {
      if (
        !clean.length ||
        normalizarTexto_(
          clean[
            clean.length - 1
          ]
        ) !==
          normalizarTexto_(
            word
          )
      ) {
        clean.push(
          word
        );
      }
    }
  );

  return clean
    .join(
      ' '
    )
    .trim();
}

function extrairServicoAssinaturaV121B_(
  texto
) {
  const raw =
    String(
      texto || ''
    ).trim();

  const patterns = [
    /\bassinei\s+(?:o|a|um|uma)?\s*(.+?)(?=\s+(?:no|na)\s+(?:credito|crédito|debito|débito)|\s+para\s+ser\s+cobrad[oa]|\s+(?:no\s+)?valor\s+(?:de\s+)?|\s+por\s+(?:r\$\s*)?\d|\s+todo\s+dia|\s+mensal(?:mente)?|\s*$)/i,
    /\bassino\s+(?:o|a|um|uma)?\s*(.+?)(?=\s+(?:no|na)\s+(?:credito|crédito|debito|débito)|\s+por\s+(?:r\$\s*)?\d|\s+todo\s+dia|\s+mensal(?:mente)?|\s*$)/i,
    /\bcadastre\s+(.+?)\s+como\s+assinatura\b/i,
    /\badicione\s+(.+?)\s+como\s+assinatura\b/i
  ];

  for (
    let i = 0;
    i < patterns.length;
    i += 1
  ) {
    const match =
      raw.match(
        patterns[i]
      );

    if (
      match &&
      match[1]
    ) {
      const service =
        limparServicoAssinaturaV121B_(
          match[1]
        );

      if (service) {
        return service;
      }
    }
  }

  return '';
}

function extrairMeioAssinaturaV121B_(
  texto
) {
  const normalized =
    normalizarTexto_(
      texto || ''
    );

  if (
    /\bcredito\b/.test(
      normalized
    )
  ) {
    return 'Credito';
  }

  if (
    /\bdebito\b/.test(
      normalized
    )
  ) {
    return 'Debito';
  }

  if (
    /\bpix\b/.test(
      normalized
    )
  ) {
    return 'Pix';
  }

  if (
    /\bboleto\b/.test(
      normalized
    )
  ) {
    return 'Boleto';
  }

  if (
    /\bdinheiro\b/.test(
      normalized
    )
  ) {
    return 'Dinheiro';
  }

  return 'Nao informado';
}

function cartaoCitadoAssinaturaV121B_(
  texto,
  cards
) {
  const normalized =
    normalizarTexto_(
      texto || ''
    );

  const list =
    Array.isArray(
      cards
    )
      ? cards
      : [];

  const found =
    list.find(
      card => {
        const name =
          normalizarTexto_(
            card &&
            card.nome
          );

        return (
          name &&
          normalized.includes(
            name
          )
        );
      }
    );

  return found
    ? String(
        found.nome || ''
      ).trim()
    : '';
}

function fallbackCriacaoAssinaturaV121B_(
  texto,
  cards
) {
  const service =
    extrairServicoAssinaturaV121B_(
      texto
    );

  const value =
    extrairValorAssinaturaV121B_(
      texto
    );

  const day =
    extrairDiaCobrancaAssinaturaV121_(
      texto
    );

  if (
    !service ||
    value ===
      null ||
    day ===
      null
  ) {
    return {
      ok: false
    };
  }

  const payment =
    extrairMeioAssinaturaV121B_(
      texto
    );

  return {
    ok: true,
    tx: {
      operacao:
        'CriarAssinatura',
      servicoAssinatura:
        service,
      valorAssinatura:
        value,
      diaAssinatura:
        day,
      meioPagamento:
        payment,
      cartao:
        payment ===
          'Credito'
          ? cartaoCitadoAssinaturaV121B_(
              texto,
              cards
            )
          : '',
      frequenciaRecorrencia:
        'Mensal',
      precisaRevisao:
        false,
      motivoRevisao:
        '',
      observacao:
        String(
          texto || ''
        ).trim()
    }
  };
}

function interpretarCriacaoAssinaturaFocadaV121B_(
  texto,
  context
) {
  const cards =
    context &&
    Array.isArray(
      context.cards
    )
      ? context.cards
      : [];

  const fallback =
    fallbackCriacaoAssinaturaV121B_(
      texto,
      cards
    );

  const schema = {
    type:
      'OBJECT',
    properties: {
      operacao: {
        type:
          'STRING',
        enum: [
          'CriarAssinatura'
        ]
      },
      servicoAssinatura: {
        type:
          'STRING'
      },
      valorAssinatura: {
        type:
          'NUMBER'
      },
      diaAssinatura: {
        type:
          'INTEGER'
      },
      planoAssinatura: {
        type:
          'STRING'
      },
      meioPagamento: {
        type:
          'STRING',
        enum: [
          'Pix',
          'Debito',
          'Credito',
          'Dinheiro',
          'Boleto',
          'Outro',
          'Nao informado'
        ]
      },
      cartao: {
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
    },
    required: [
      'operacao',
      'precisaRevisao',
      'motivoRevisao'
    ]
  };

  const cardsText =
    cards.length
      ? cards
          .map(
            card =>
              String(
                card.nome || ''
              )
          )
          .filter(Boolean)
          .join(', ')
      : 'nenhum';

  const payload = {
    systemInstruction: {
      parts: [
        {
          text: [
            'Interprete somente um pedido de CRIACAO DE ASSINATURA mensal em portugues do Brasil.',
            'Retorne um unico JSON curto e valido.',
            'Nao retorne campos fora do schema.',
            'operacao deve ser CriarAssinatura.',
            'servicoAssinatura e o nome do servico.',
            'valorAssinatura e o valor mensal positivo.',
            'diaAssinatura e o dia mensal de cobranca entre 1 e 31.',
            'meioPagamento use Credito quando o usuario disser credito.',
            'cartao so deve ser preenchido se o usuario identificar claramente um dos cartoes cadastrados.',
            'Cartoes cadastrados: ' +
              cardsText +
              '.',
            'Se servico, valor ou dia nao puderem ser identificados, marque precisaRevisao=true e explique em motivoRevisao.'
          ].join(
            '\n'
          )
        }
      ]
    },
    contents: [
      {
        parts: [
          {
            text:
              'Pedido:\n<<<' +
              String(
                texto || ''
              ) +
              '>>>'
          }
        ]
      }
    ],
    generationConfig: {
      temperature:
        0,
      maxOutputTokens:
        500,
      responseMimeType:
        'application/json',
      responseSchema:
        schema
    }
  };

  try {
    const apiKey =
      getApiKey_();

    const url =
      'https://generativelanguage.googleapis.com/v1beta/models/' +
      encodeURIComponent(
        FINANCE_AI.MODEL
      ) +
      ':generateContent';

    const response =
      UrlFetchApp.fetch(
        url,
        {
          method:
            'post',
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
      status >= 200 &&
      status < 300
    ) {
      const apiData =
        JSON.parse(
          response.getContentText()
        );

      const parts =
        (
          (
            (
              apiData.candidates ||
              []
            )[0] ||
            {}
          ).content ||
          {}
        ).parts ||
        [];

      const jsonText =
        parts
          .map(
            part =>
              part.text || ''
          )
          .join(
            ''
          )
          .trim();

      const parsed =
        parseJsonEstruturadoV53_(
          jsonText
        );

      if (
        parsed.ok &&
        parsed.valor
      ) {
        const tx =
          normalizarCamposAssinaturaV121_(
            parsed.valor,
            texto
          );

        // O fallback deterministico preenche somente ausencias
        // obvias; campos validos do schema focado prevalecem.
        if (
          fallback.ok
        ) {
          if (
            !String(
              tx.servicoAssinatura ||
              ''
            ).trim()
          ) {
            tx.servicoAssinatura =
              fallback.tx.servicoAssinatura;
          }

          if (
            !Number(
              tx.valorAssinatura ||
              0
            )
          ) {
            tx.valorAssinatura =
              fallback.tx.valorAssinatura;
          }

          if (
            !Number(
              tx.diaAssinatura ||
              0
            )
          ) {
            tx.diaAssinatura =
              fallback.tx.diaAssinatura;
          }

          if (
            normalizarTexto_(
              tx.meioPagamento
            ) ===
              'nao informado' ||
            !String(
              tx.meioPagamento ||
              ''
            ).trim()
          ) {
            tx.meioPagamento =
              fallback.tx.meioPagamento;
          }

          if (
            !String(
              tx.cartao ||
              ''
            ).trim() &&
            fallback.tx.cartao
          ) {
            tx.cartao =
              fallback.tx.cartao;
          }
        }

        return {
          ok: true,
          tx:
            tx,
          origem:
            'gemini-focado'
        };
      }
    }
  } catch (e) {
    // Se a chamada focada falhar, ainda existe o fallback
    // deterministico para pedidos claros e completos.
  }

  if (
    fallback.ok
  ) {
    return {
      ok: true,
      tx:
        fallback.tx,
      origem:
        'fallback-deterministico'
    };
  }

  return {
    ok: false
  };
}


// ===================================================================
// FINANCE AI LITE v1.2.1 - FIX3 MOVIMENTACOES
//
// Problema:
// Movimentacoes simples ainda atravessavam o schema global gigante.
// Mesmo com maxOutputTokens=2600, o Gemini podia encerrar em MAX_TOKENS
// antes de produzir um JSON valido.
//
// Solucao:
// - detectar criacoes claras de receita/despesa;
// - interpretar com schema pequeno e focado;
// - complementar campos obvios de forma deterministica;
// - executar pelo mesmo motor financeiro deterministico.
// ===================================================================

function pareceMovimentacaoSimplesV121C_(
  texto
) {
  const normalized =
    normalizarTexto_(
      texto || ''
    );

  if (!normalized) {
    return false;
  }

  // Fluxos especializados que NAO devem ser interceptados.
  if (
    /\btransfer\w*\b/.test(
      normalized
    ) ||
    /\bfatura\b/.test(
      normalized
    ) ||
    /\bassin\w*\b/.test(
      normalized
    ) ||
    /\brecorr\w*\b/.test(
      normalized
    ) ||
    /\b(?:todo\s+mes|todo\s+dia|mensalmente)\b/.test(
      normalized
    ) ||
    /\b(?:edite|editar|altere|alterar|exclua|excluir|delete|deletar|desfazer)\b/.test(
      normalized
    )
  ) {
    return false;
  }

  // Evita capturar perguntas/consultas.
  if (
    /^(?:quanto|qual|quais|como|onde|quando|mostre|liste|compare|resuma|analise)\b/.test(
      normalized
    )
  ) {
    return false;
  }

  const expense =
    /\b(?:gastei|paguei|comprei|desembolsei|vou\s+gastar|vou\s+pagar|vou\s+comprar|irei\s+gastar|irei\s+pagar|irei\s+comprar|gastarei|pagarei|comprarei)\b/.test(
      normalized
    );

  const income =
    /\b(?:recebi|ganhei|vendi|entrou|caiu|vou\s+receber|vou\s+ganhar|irei\s+receber|irei\s+ganhar|receberei|ganharei|vai\s+entrar|vai\s+cair)\b/.test(
      normalized
    );

  return (
    expense ||
    income
  );
}

function tipoMovimentacaoTextoV121C_(
  texto
) {
  const normalized =
    normalizarTexto_(
      texto || ''
    );

  if (
    /\b(?:recebi|ganhei|vendi|entrou|caiu|vou\s+receber|vou\s+ganhar|irei\s+receber|irei\s+ganhar|receberei|ganharei|vai\s+entrar|vai\s+cair)\b/.test(
      normalized
    )
  ) {
    return 'Receita';
  }

  if (
    /\b(?:gastei|paguei|comprei|desembolsei|vou\s+gastar|vou\s+pagar|vou\s+comprar|irei\s+gastar|irei\s+pagar|irei\s+comprar|gastarei|pagarei|comprarei)\b/.test(
      normalized
    )
  ) {
    return 'Despesa';
  }

  return '';
}

function numeroMoedaV121C_(
  raw
) {
  let text =
    String(
      raw || ''
    )
      .trim()
      .replace(
        /\s/g,
        ''
      );

  if (!text) {
    return null;
  }

  if (
    text.includes(
      ','
    )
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
  }

  const value =
    Number(
      text
    );

  return (
    Number.isFinite(
      value
    ) &&
    value > 0
  )
    ? value
    : null;
}

function extrairValorMovimentacaoV121C_(
  texto
) {
  const raw =
    String(
      texto || ''
    );

  const patterns = [
    /\b(?:gastei|paguei|comprei|desembolsei|recebi|ganhei|vendi|vou\s+receber|vou\s+ganhar|vou\s+gastar|vou\s+pagar|vou\s+comprar|irei\s+receber|irei\s+ganhar|irei\s+gastar|irei\s+pagar|irei\s+comprar|receberei|ganharei|gastarei|pagarei|comprarei)\s+(?:r\$\s*)?(\d+(?:\.\d{3})*(?:,\d{1,2})?|\d+(?:\.\d{1,2})?)/i,
    /r\$\s*(\d+(?:\.\d{3})*(?:,\d{1,2})?|\d+(?:\.\d{1,2})?)/i,
    /\b(\d+[,.]\d{1,2})\b/
  ];

  for (
    let i = 0;
    i < patterns.length;
    i += 1
  ) {
    const match =
      raw.match(
        patterns[i]
      );

    if (!match) {
      continue;
    }

    const value =
      numeroMoedaV121C_(
        match[1]
      );

    if (
      value !==
        null
    ) {
      return value;
    }
  }

  return null;
}

function isoDataCalendarioV121C_(
  year,
  month,
  day
) {
  const y =
    Number(
      year
    );

  const m =
    Number(
      month
    );

  const d =
    Number(
      day
    );

  const date =
    new Date(
      y,
      m - 1,
      d,
      12,
      0,
      0,
      0
    );

  if (
    date.getFullYear() !==
      y ||
    date.getMonth() !==
      m - 1 ||
    date.getDate() !==
      d
  ) {
    return '';
  }

  return [
    String(y).padStart(
      4,
      '0'
    ),
    String(m).padStart(
      2,
      '0'
    ),
    String(d).padStart(
      2,
      '0'
    )
  ].join(
    '-'
  );
}

function dataHojeLocalV121C_() {
  return Utilities.formatDate(
    new Date(),
    FINANCE_AI.TIMEZONE,
    'yyyy-MM-dd'
  );
}

function deslocarDataIsoV121C_(
  iso,
  dias
) {
  const base =
    parseIsoDate_(
      iso
    );

  base.setDate(
    base.getDate() +
      Number(
        dias || 0
      )
  );

  return Utilities.formatDate(
    base,
    FINANCE_AI.TIMEZONE,
    'yyyy-MM-dd'
  );
}

function extrairDataMovimentacaoV121C_(
  texto
) {
  const raw =
    String(
      texto || ''
    );

  // Data explicita tem prioridade sobre termos relativos.
  const br =
    raw.match(
      /\b(0?[1-9]|[12]\d|3[01])\/(0?[1-9]|1[0-2])\/(\d{4})\b/
    );

  if (br) {
    return isoDataCalendarioV121C_(
      br[3],
      br[2],
      br[1]
    );
  }

  const brSemAno =
    raw.match(
      /\b(?:dia\s+)?(0?[1-9]|[12]\d|3[01])\/(0?[1-9]|1[0-2])\b/i
    );

  if (brSemAno) {
    const hoje =
      parseIsoDate_(
        dataHojeLocalV121C_()
      );

    return isoDataCalendarioV121C_(
      hoje.getFullYear(),
      brSemAno[2],
      brSemAno[1]
    );
  }

  const iso =
    raw.match(
      /\b(\d{4})-(\d{2})-(\d{2})\b/
    );

  if (iso) {
    return isoDataCalendarioV121C_(
      iso[1],
      iso[2],
      iso[3]
    );
  }

  const normalized =
    normalizarTexto_(
      raw
    );

  const today =
    dataHojeLocalV121C_();

  if (
    /\banteontem\b/.test(
      normalized
    )
  ) {
    return deslocarDataIsoV121C_(
      today,
      -2
    );
  }

  if (
    /\bontem\b/.test(
      normalized
    )
  ) {
    return deslocarDataIsoV121C_(
      today,
      -1
    );
  }

  return today;
}

function extrairMeioMovimentacaoV121C_(
  texto
) {
  const normalized =
    normalizarTexto_(
      texto || ''
    );

  if (
    /\bpix\b/.test(
      normalized
    )
  ) {
    return 'Pix';
  }

  if (
    /\bcredito\b/.test(
      normalized
    ) ||
    (
      /\bcartao\b/.test(
        normalized
      ) &&
      !/\bdebito\b/.test(
        normalized
      )
    )
  ) {
    return 'Credito';
  }

  if (
    /\bdebito\b/.test(
      normalized
    )
  ) {
    return 'Debito';
  }

  if (
    /\bdinheiro\b/.test(
      normalized
    )
  ) {
    return 'Dinheiro';
  }

  if (
    /\bboleto\b/.test(
      normalized
    )
  ) {
    return 'Boleto';
  }

  return 'Nao informado';
}

function extrairParcelasMovimentacaoV121C_(
  texto
) {
  const raw =
    String(
      texto || ''
    );

  const patterns = [
    /\bem\s+(\d{1,2})\s*x\b/i,
    /\b(\d{1,2})\s*x\b/i,
    /\b(\d{1,2})\s+parcelas?\b/i
  ];

  for (
    let i = 0;
    i < patterns.length;
    i += 1
  ) {
    const match =
      raw.match(
        patterns[i]
      );

    if (match) {
      const count =
        Number(
          match[1]
        );

      if (
        Number.isInteger(
          count
        ) &&
        count >= 1 &&
        count <= 60
      ) {
        return count;
      }
    }
  }

  return 1;
}

function entidadeCitadaMovimentacaoV121C_(
  texto,
  list,
  campoNome,
  campoAlternativo
) {
  const normalized =
    normalizarTexto_(
      texto || ''
    );

  const items =
    Array.isArray(
      list
    )
      ? list
      : [];

  const found =
    items.find(
      item => {
        const primary =
          normalizarTexto_(
            item &&
            item[
              campoNome
            ]
          );

        const secondary =
          normalizarTexto_(
            item &&
            campoAlternativo
              ? item[
                  campoAlternativo
                ]
              : ''
          );

        return (
          (
            primary &&
            normalized.includes(
              primary
            )
          ) ||
          (
            secondary &&
            normalized.includes(
              secondary
            )
          )
        );
      }
    );

  return found
    ? String(
        found[
          campoNome
        ] ||
        ''
      ).trim()
    : '';
}

function extrairDescricaoMovimentacaoV121C_(
  texto
) {
  const raw =
    String(
      texto || ''
    )
      .trim();

  // Foco no trecho apos o valor:
  // "gastei 70,00 no cabeleireiro ontem ..."
  const pattern =
    /\b(?:gastei|paguei|comprei|desembolsei|recebi|ganhei|vendi|vou\s+receber|vou\s+ganhar|vou\s+gastar|vou\s+pagar|vou\s+comprar|irei\s+receber|irei\s+ganhar|irei\s+gastar|irei\s+pagar|irei\s+comprar|receberei|ganharei|gastarei|pagarei|comprarei)\s+(?:r\$\s*)?\d+(?:\.\d{3})*(?:,\d{1,2})?(?:\s+(?:no|na|em|com|de|do|da))?\s+(.+?)(?=\s+(?:hoje|ontem|anteontem)\b|\s+(?:no|na)\s+conta\b|\s+(?:no|na)\s+cart[aã]o\b|\s+cart[aã]o\b|\s+(?:no|na)\s+cr[eé]dito\b|\s+(?:no|na)\s+d[eé]bito\b|\s+(?:pelo|via)\s+pix\b|\s+em\s+\d{1,2}\s*x\b|\s+\d{1,2}\s+parcelas?\b|\s+\d{1,2}\/\d{1,2}(?:\/\d{4})?\b|$)/i;

  const match =
    raw.match(
      pattern
    );

  if (
    match &&
    match[1]
  ) {
    return String(
      match[1]
    )
      .trim()
      .replace(
        /^[\s,;:\-]+|[\s,;:\-]+$/g,
        ''
      );
  }

  return '';
}

function categoriaPadraoMovimentacaoV121C_(
  tipo,
  categories
) {
  const list =
    Array.isArray(
      categories
    )
      ? categories
      : [];

  const preferred =
    tipo ===
      'Receita'
      ? [
          'Outras receitas',
          'Outros'
        ]
      : [
          'Outros',
          'Outras despesas'
        ];

  for (
    let i = 0;
    i < preferred.length;
    i += 1
  ) {
    const wanted =
      normalizarTexto_(
        preferred[i]
      );

    const found =
      list.find(
        category =>
          normalizarTexto_(
            category
          ) ===
            wanted
      );

    if (found) {
      return found;
    }
  }

  return preferred[0];
}

function fallbackMovimentacaoV121C_(
  texto,
  context
) {
  const tipo =
    tipoMovimentacaoTextoV121C_(
      texto
    );

  const valor =
    extrairValorMovimentacaoV121C_(
      texto
    );

  const data =
    extrairDataMovimentacaoV121C_(
      texto
    );

  if (
    !tipo ||
    valor ===
      null ||
    !data
  ) {
    return {
      ok: false
    };
  }

  const ctx =
    context ||
    {};

  const meio =
    extrairMeioMovimentacaoV121C_(
      texto
    );

  const cartao =
    entidadeCitadaMovimentacaoV121C_(
      texto,
      ctx.cards || [],
      'nome',
      'instituicao'
    );

  const conta =
    entidadeCitadaMovimentacaoV121C_(
      texto,
      ctx.accountDetails || [],
      'nome',
      'instituicao'
    );

  const descricao =
    extrairDescricaoMovimentacaoV121C_(
      texto
    ) ||
    (
      tipo ===
        'Receita'
        ? 'Receita'
        : 'Despesa'
    );

  return {
    ok: true,
    tx: {
      operacao:
        'Movimentacao',
      data:
        data,
      tipo:
        tipo,
      descricao:
        descricao,
      categoria:
        categoriaPadraoMovimentacaoV121C_(
          tipo,
          ctx.categories || []
        ),
      valor:
        valor,
      conta:
        conta ||
        'Nao informado',
      meioPagamento:
        meio,
      cartao:
        meio ===
          'Credito'
          ? cartao
          : '',
      parcelas:
        extrairParcelasMovimentacaoV121C_(
          texto
        ),
      observacao:
        '',
      precisaRevisao:
        false,
      motivoRevisao:
        ''
    }
  };
}

function interpretarMovimentacaoFocadaV121C_(
  texto,
  context
) {
  const ctx =
    context ||
    {};

  const fallback =
    fallbackMovimentacaoV121C_(
      texto,
      ctx
    );

  const categoriesText =
    Array.isArray(
      ctx.categories
    ) &&
    ctx.categories.length
      ? ctx.categories.join(
          ', '
        )
      : 'nenhuma';

  const accountsText =
    Array.isArray(
      ctx.accountDetails
    ) &&
    ctx.accountDetails.length
      ? ctx.accountDetails
          .map(
            item =>
              String(
                item.nome || ''
              )
          )
          .filter(Boolean)
          .join(', ')
      : 'nenhuma';

  const cardsText =
    Array.isArray(
      ctx.cards
    ) &&
    ctx.cards.length
      ? ctx.cards
          .map(
            item =>
              String(
                item.nome || ''
              )
          )
          .filter(Boolean)
          .join(', ')
      : 'nenhum';

  const schema = {
    type:
      'OBJECT',
    properties: {
      operacao: {
        type:
          'STRING',
        enum: [
          'Movimentacao'
        ]
      },
      data: {
        type:
          'STRING'
      },
      tipo: {
        type:
          'STRING',
        enum: [
          'Receita',
          'Despesa'
        ]
      },
      favorecido: { type: 'STRING' },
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
          'STRING',
        enum: [
          'Pix',
          'Debito',
          'Credito',
          'Dinheiro',
          'Boleto',
          'Outro',
          'Nao informado'
        ]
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
    },
    required: [
      'operacao',
      'precisaRevisao',
      'motivoRevisao'
    ]
  };

  const today =
    dataHojeLocalV121C_();

  const payload = {
    systemInstruction: {
      parts: [
        {
          text: [
            'Interprete somente UMA receita ou despesa avulsa em portugues do Brasil.',
            'Retorne um unico JSON curto e valido.',
            'Nao retorne campos fora do schema.',
            'operacao deve ser Movimentacao.',
            'favorecido identifica somente a pessoa ou empresa que recebeu um pagamento explicitamente citado; senao deixe vazio. Nao confunda com conta ou categoria.',
            'Pagamentos ou Pix para terceiros sao Despesa. Nao invente destinatario ou finalidade.',
            'Data atual: ' +
              today +
              '.',
            'Se houver data explicita DD/MM/AAAA, converta para YYYY-MM-DD.',
            'Se o usuario disser ontem e nao houver data explicita, use o dia anterior a data atual.',
            'gastei, paguei ou comprei normalmente indicam Despesa.',
            'recebi, ganhei ou vendi normalmente indicam Receita.',
            'Se o usuario disser cartao/cartao de credito, use meioPagamento=Credito.',
            'Se disser cartao sem indicar qual cartao, deixe cartao vazio.',
            'Parcelas=1 quando nao houver parcelamento.',
            'Categorias cadastradas: ' +
              categoriesText +
              '.',
            'Escolha uma categoria cadastrada quando houver correspondencia clara.',
            'Contas cadastradas: ' +
              accountsText +
              '.',
            'Cartoes cadastrados: ' +
              cardsText +
              '.',
            'Se o usuario nao informar conta em uma compra no credito, nao exija conta.',
            'Se for Pix sem conta identificavel, marque precisaRevisao=true e pergunte qual conta foi usada.',
            'Valor, tipo e data sao essenciais.'
          ].join(
            '\n'
          )
        }
      ]
    },
    contents: [
      {
        parts: [
          {
            text:
              'Lancamento:\n<<<' +
              String(
                texto || ''
              ) +
              '>>>'
          }
        ]
      }
    ],
    generationConfig: {
      temperature:
        0,
      maxOutputTokens:
        700,
      responseMimeType:
        'application/json',
      responseSchema:
        schema
    }
  };

  try {
    const apiKey =
      getApiKey_();

    const url =
      'https://generativelanguage.googleapis.com/v1beta/models/' +
      encodeURIComponent(
        FINANCE_AI.MODEL
      ) +
      ':generateContent';

    const response =
      UrlFetchApp.fetch(
        url,
        {
          method:
            'post',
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
      status >= 200 &&
      status < 300
    ) {
      const apiData =
        JSON.parse(
          response.getContentText()
        );

      const parts =
        (
          (
            (
              apiData.candidates ||
              []
            )[0] ||
            {}
          ).content ||
          {}
        ).parts ||
        [];

      const jsonText =
        parts
          .map(
            part =>
              part.text || ''
          )
          .join(
            ''
          )
          .trim();

      const parsed =
        parseJsonEstruturadoV53_(
          jsonText
        );

      if (
        parsed.ok &&
        parsed.valor
      ) {
        const tx =
          Object.assign(
            {},
            parsed.valor
          );

        if (
          fallback.ok
        ) {
          if (
            !String(
              tx.data ||
              ''
            ).trim()
          ) {
            tx.data =
              fallback.tx.data;
          }

          if (
            !String(
              tx.tipo ||
              ''
            ).trim()
          ) {
            tx.tipo =
              fallback.tx.tipo;
          }

          if (
            !String(
              tx.descricao ||
              ''
            ).trim()
          ) {
            tx.descricao =
              fallback.tx.descricao;
          }

          if (
            !String(
              tx.categoria ||
              ''
            ).trim()
          ) {
            tx.categoria =
              fallback.tx.categoria;
          }

          if (
            !Number(
              tx.valor ||
              0
            )
          ) {
            tx.valor =
              fallback.tx.valor;
          }

          if (
            !String(
              tx.conta ||
              ''
            ).trim()
          ) {
            tx.conta =
              fallback.tx.conta;
          }

          if (
            !String(
              tx.meioPagamento ||
              ''
            ).trim() ||
            normalizarTexto_(
              tx.meioPagamento
            ) ===
              'nao informado'
          ) {
            tx.meioPagamento =
              fallback.tx.meioPagamento;
          }

          if (
            !String(
              tx.cartao ||
              ''
            ).trim()
          ) {
            tx.cartao =
              fallback.tx.cartao;
          }

          if (
            !Number(
              tx.parcelas ||
              0
            )
          ) {
            tx.parcelas =
              fallback.tx.parcelas;
          }
        }

        tx.operacao =
          'Movimentacao';

        if (
          !Number(
            tx.parcelas ||
            0
          )
        ) {
          tx.parcelas =
            1;
        }

        return {
          ok: true,
          tx:
            tx,
          origem:
            'gemini-focado'
        };
      }
    }
  } catch (e) {
    // O fallback abaixo trata pedidos simples completos.
  }

  if (
    fallback.ok
  ) {
    return {
      ok: true,
      tx:
        fallback.tx,
      origem:
        'fallback-deterministico'
    };
  }

  return {
    ok: false
  };
}

function executarMovimentacaoSimplesV121C_(
  tx,
  texto,
  context
) {
  const validation =
    validarTransacao_(
      tx
    );

  if (!validation.ok) {
    return {
      ok: false,
      mensagem:
        validation.mensagem,
      transacao:
        tx
    };
  }

  if (
    tx.precisaRevisao
  ) {
    return {
      ok: false,
      precisaRevisao:
        true,
      mensagem:
        tx.motivoRevisao ||
        'O lancamento precisa de mais informacoes.',
      transacao:
        tx
    };
  }

  const politicaCategoria =
    aplicarPoliticaCategoriaRC3F36_(
      tx,
      texto,
      context
    );

  if (!politicaCategoria.ok) {
    return {
      ok: false,
      precisaRevisao:
        true,
      mensagem:
        politicaCategoria.mensagem,
      transacao:
        tx
    };
  }

  tx =
    politicaCategoria.transacao;

  const contaNaoInformada =
    !tx.conta ||
    [
      'nao informado',
      'não informado',
      ''
    ].includes(
      normalizarTexto_(
        tx.conta
      )
    );

  if (
    tx.meioPagamento ===
      'Pix' &&
    contaNaoInformada
  ) {
    return {
      ok: false,
      precisaRevisao:
        true,
      mensagem:
        'Qual conta foi usada para o Pix?',
      transacao:
        tx
    };
  }

  const regraCartao =
    aplicarRegraCartao_(
      tx,
      context
    );

  if (!regraCartao.ok) {
    return {
      ok: false,
      precisaRevisao:
        true,
      mensagem:
        regraCartao.mensagem,
      transacao:
        tx
    };
  }

  tx =
    regraCartao.transacao;

  const sheet =
    getFinanceSpreadsheet_()
      .getSheetByName(
        FINANCE_AI.SHEETS.TRANSACTIONS
      );

  if (!sheet) {
    return {
      ok: false,
      mensagem:
        'A aba Transacoes nao existe. Execute Configurar planilha.'
    };
  }

  if (
    tx.meioPagamento ===
      'Credito'
  ) {
    return registrarCompraCredito_(
      sheet,
      tx,
      texto,
      regraCartao.cartaoSelecionado
    );
  }

  const row = [
    Utilities.getUuid(),
    parseIsoDate_(
      tx.data
    ),
    safeText_(
      tx.tipo
    ),
    safeText_(
      tx.descricao
    ),
    safeText_(
      tx.categoria
    ),
    Number(
      tx.valor
    ),
    safeText_(
      tx.conta ||
      'Nao informado'
    ),
    safeText_(
      tx.meioPagamento ||
      'Nao informado'
    ),
    safeText_(
      tx.cartao ||
      ''
    ),
    Math.max(
      1,
      Number(
        tx.parcelas ||
        1
      )
    ),
    safeText_(
      tx.observacao ||
      ''
    ),
    safeText_(
      texto
    ),
    new Date(),
    '',
    '',
    '',
    safeText_(tx.favorecido || '')
  ];

  sheet.appendRow(
    row
  );

  formatarLinhaTransacao_(
    sheet,
    sheet.getLastRow()
  );

  atualizarResumoFinanceiro_();

  return {
    ok: true,
    mensagem:
      montarConfirmacao_(
        tx
      ),
    transacao:
      tx,
    linha:
      sheet.getLastRow()
  };
}


// ===================================================================
// FINANCE AI LITE v1.2.2
// ROTEAMENTO ESTRUTURADO EM DUAS ETAPAS
//
// REGRA ARQUITETURAL:
// NENHUMA solicitacao generica deve enviar o schema global completo
// (93+ propriedades) para o Gemini.
//
// Etapa 1: determina somente a operacao.
// Etapa 2: monta responseSchema apenas com os campos daquela operacao.
//
// Isso elimina a classe de falha MAX_TOKENS causada pelo schema monolitico.
// ===================================================================

