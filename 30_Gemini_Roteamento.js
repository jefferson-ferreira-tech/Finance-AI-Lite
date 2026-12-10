function operacoesFinanceAiV122_() {
  return [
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
}

function ehIntencaoPagamentoFaturaMutacaoV122_(texto) {
  const t =
    normalizarTexto_(
      texto || ''
    );

  if (!t) {
    return false;
  }

  if (
    !/\bfaturas?\b/.test(
      t
    )
  ) {
    return false;
  }

  const acaoPagamento =
    /\b(?:paguei|pagar|quitei|quitar|pagamento|registrar|registre|registrado|registrando|baixar|baixe|baixado|baixando|liquidar|liquide|liquidado|liquidando|quitar|quite|quitei|quitado|quitacao|quita[cç][aã]o|efetuar|efetuei|efetuado|efetuando|lancar|lan[cç]ar|lancei)\b/.test(
      t
    ) &&
    /\b(?:pagamento|pagar|paguei|quitar|quitei|quite|quitado|quitacao|quita[cç][aã]o|baixar|baixe|baixado|liquidar|liquide|liquidado|efetuar|efetuei|efetuado|fatura|cartao|cart[aã]o)\b/.test(
      t
    );

  if (!acaoPagamento) {
    return false;
  }

  const consultaInformativa =
    (
      /^(?:quanto|qual|quais|como|onde|quando|liste|listar|mostre|mostrar|compare|comparar|resuma|resumir|analise|analisar)\b/.test(
        t
      ) &&
      !/\b(?:registrar|registre|registrado|registrando|baixar|baixe|baixado|baixando|liquidar|liquide|liquidado|liquidando|efetuar|efetuei|efetuado|efetuando|lancar|lan[cç]ar|lancei)\b/.test(
        t
      )
    ) ||
    /\b(?:quanto\s+falta\s+pagar|saldo\s+(?:da|de)\s+fatura|status\s+(?:da|de)\s+fatura|fatura\s+(?:ja\s+)?foi\s+paga|fatura\s+paga|fatura\s+esta\s+paga|fatura\s+est[aá]\s+paga)\b/.test(
      t
    );

  if (consultaInformativa) {
    return false;
  }

  return true;
}

function rotearOperacaoDeterministicaV122_(
  texto
) {
  if (pagamentoAvulsoV126_(texto) && extrairDestinatarioV126_(texto)) {
    const destinoV126 = analisarDestinoV126_(texto, getFinanceContext_());
    if (destinoV126 && destinoV126.tipo === 'terceiro') return 'Movimentacao';
  }
  const t =
    normalizarTexto_(
      texto || ''
    );

  if (!t) {
    return '';
  }

  // Ações explícitas e mutações têm prioridade.
  if (
    /\b(?:desfazer|reverter|voltar)\b/.test(
      t
    ) &&
    /\b(?:ultima|operacao|edicao|exclusao|alteracao)\b/.test(
      t
    )
  ) {
    return 'DesfazerOperacao';
  }

  if (
    /\b(?:excluir|exclua|apagar|apague|deletar|delete|remover|remova)\b/.test(
      t
    ) &&
    /\b(?:transacao|lancamento|gasto|despesa|receita|compra)\b/.test(
      t
    )
  ) {
    return 'ExcluirTransacao';
  }

  if (
    /\b(?:editar|edite|alterar|altere|corrigir|corrija|mudar|mude)\b/.test(
      t
    ) &&
    /\b(?:transacao|lancamento|gasto|despesa|receita|compra|categoria|valor)\b/.test(
      t
    )
  ) {
    return 'EditarTransacao';
  }

  // Pagamento/baixa/quitação de fatura tem prioridade sobre consultas de fatura.
  if (
    ehIntencaoPagamentoFaturaMutacaoV122_(
      texto
    )
  ) {
    return 'PagamentoFatura';
  }

  // RC3 F1.2 — perguntas sobre status/saldo da fatura
  // são consultas; pedidos explícitos de quitação continuam sendo mutações.
  const consultaInformativaFaturaRC3 =
    /\bfaturas?\b/.test(
      t
    ) &&
    (
      /^(?:quanto|qual|quais|como|onde|quando|mostre|liste|compare|resuma|analise)\b/.test(
        t
      ) ||
      /\b(?:quanto\s+falta\s+pagar|saldo\s+(?:da|de)\s+fatura|status\s+(?:da|de)\s+fatura|fatura\s+(?:ja\s+)?foi\s+paga)\b/.test(
        t
      )
    );

  if (
    consultaInformativaFaturaRC3
  ) {
    return 'ConsultaFaturas';
  }

  // Demais consultas de fatura têm rota própria.
  if (
    /\bfaturas?\b/.test(
      t
    )
  ) {
    return 'ConsultaFaturas';
  }

  if (
    /\btransfer\w*\b/.test(
      t
    ) &&
    /\b(?:conta|santander|nubank|caixa|banco|poupanca|reserva)\b/.test(
      t
    )
  ) {
    return 'TransferenciaConta';
  }

  if (
    pareceCriacaoAssinaturaV121B_(
      texto
    )
  ) {
    return 'CriarAssinatura';
  }

  if (
    /\b(?:cancelar|cancele|pausar|pause|reativar|reative)\b/.test(
      t
    ) &&
    /\bassinatura\b/.test(
      t
    )
  ) {
    return 'StatusAssinatura';
  }

  if (
    /\b(?:alterar|altere|mudar|mude|trocar|troque)\b/.test(
      t
    ) &&
    /\bassinatura\b/.test(
      t
    )
  ) {
    return 'AlterarAssinatura';
  }

  if (
    /\bassinaturas?\b/.test(
      t
    ) &&
    /^(?:quanto|qual|quais|liste|listar|mostre|mostrar|como)\b/.test(
      t
    )
  ) {
    return 'ConsultaAssinaturas';
  }

  const metaExplicitaV122 =
    /\b(?:meta|objetivo)\b/.test(
      t
    );

  const intencaoCriarMetaV122 =
    (
      /\b(?:quero|pretendo|vou|irei)\s+(?:juntar|economizar|guardar)\b/.test(
        t
      ) ||
      /\b(?:juntar|economizar|guardar)\b/.test(
        t
      ) &&
      /\b(?:para|ate)\b/.test(
        t
      )
    ) &&
    /\b\d+(?:[.,]\d+)?\b/.test(
      t
    ) &&
    (
      /\bpara\b/.test(
        t
      ) ||
      /\bate\b/.test(
        t
      ) ||
      /\b(?:reserva|viagem|emergencia|entrada|carro|casa|curso|faculdade)\b/.test(
        t
      )
    );

  const intencaoAportarMetaV122 =
    /\b(?:aportei|aportar|guardei|separei)\b/.test(
      t
    ) &&
    (
      metaExplicitaV122 ||
      /\b(?:reserva|objetivo)\b/.test(
        t
      )
    );

  if (
    metaExplicitaV122 ||
    intencaoCriarMetaV122 ||
    intencaoAportarMetaV122
  ) {
    if (
      /\b(?:cancelar|cancele|pausar|pause|reativar|reative)\b/.test(
        t
      ) &&
      metaExplicitaV122
    ) {
      return 'StatusMeta';
    }

    if (
      intencaoAportarMetaV122
    ) {
      return 'AportarMeta';
    }

    if (
      /^(?:quanto|qual|quais|liste|listar|mostre|mostrar|como)\b/.test(
        t
      ) &&
      metaExplicitaV122
    ) {
      return 'ConsultaMetas';
    }

    if (
      intencaoCriarMetaV122 ||
      /\b(?:criar|crie)\b/.test(
        t
      ) &&
      metaExplicitaV122
    ) {
      return 'CriarMeta';
    }
  }

  if (
    /\b(?:relatorio|relatório)\b/.test(
      t
    ) &&
    /\b(?:gerar|gere|criar|crie|montar|monte|produzir|produza)\b/.test(
      t
    )
  ) {
    return 'GerarRelatorio';
  }

  if (
    pareceMovimentacaoSimplesV121C_(
      texto
    )
  ) {
    return 'Movimentacao';
  }

  if (
    /\b(?:todo\s+mes|todo\s+dia|mensalmente)\b/.test(
      t
    ) &&
    /\b(?:receita|despesa|gasto|receber|pagar|ganhar|salario|aluguel)\b/.test(
      t
    )
  ) {
    return 'Recorrencia';
  }

  // Consultas estruturadas/buscas.
  // Inclui perguntas naturais como:
  // "quanto gastei com mercado nos ultimos 3 meses?"
  // "quanto recebi de freelance este ano?"
  if (
    (
      /\b(?:mostre|liste|filtre|ranking|maior|maiores|menor|menores|compare|comparar|cresceu|crescimento|quanto)\b/.test(
        t
      ) ||
      /\b(?:gastei|recebi)\b/.test(
        t
      ) &&
      t.endsWith('?')
    ) &&
    /\b(?:gastei|gasto|gastos|despesa|despesas|recebi|receita|receitas|lancamento|lancamentos|categoria|cartao|conta|uber|mercado|freelance)\b/.test(
      t
    )
  ) {
    return 'ConsultaAvancada';
  }

  if (
    /\b(?:alerta|alertas|fora\s+do\s+normal|padrao|padrão|economizar|cortar\s+gastos|mudou|mudanca|mudança)\b/.test(
      t
    ) &&
    /^(?:qual|quais|onde|o\s+que|como|tem|ha|há)\b/.test(
      t
    )
  ) {
    return 'ConsultaInsights';
  }

  if (
    /\b(?:resumo|saude\s+financeira|diagnostico|projecao|forecast|compromissos|faturas\s+futuras|saldo\s+projetado)\b/.test(
      t
    )
  ) {
    return 'ConsultaFinanceira';
  }

  return '';
}

function rotearOperacaoGeminiV122_(
  texto
) {
  const schema = {
    type:
      'OBJECT',
    properties: {
      operacao: {
        type:
          'STRING',
        enum:
          operacoesFinanceAiV122_()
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

  const prompt = [
    'Classifique SOMENTE a operacao principal de uma solicitacao do Finance AI Lite.',
    'Nao extraia valores, datas, nomes, contas ou cartoes.',
    'Retorne somente o JSON do schema.',
    '',
    'Movimentacao = receita, despesa ou compra avulsa, inclusive futura.',
    'PagamentoFatura = pagamento/quitacao/baixa/registro de pagamento de fatura de cartao. Comandos como "registre/pague/quitei/baixe/liquide o pagamento da fatura..." sao sempre PagamentoFatura e nunca Movimentacao.',
    'ConsultaFaturas = consultar resumo, itens, status, valor, vencimento ou faturas abertas de cartao; nunca registrar, quitar, baixar ou lancar pagamento.',
    'TransferenciaConta = transferencia entre contas proprias. Pagamento, mandei, transferi ou Pix para pessoa/empresa externa = Movimentacao; nao crie uma conta para o destinatario.',
    'Recorrencia = cadastro de receita/despesa recorrente.',
    'EditarTransacao = corrigir transacao ja registrada.',
    'ExcluirTransacao = excluir transacao ja registrada.',
    'DesfazerOperacao = reverter ultima edicao/exclusao.',
    'CriarAssinatura = cadastrar assinatura mensal de servico.',
    'ConsultaAssinaturas = consultar assinaturas.',
    'AlterarAssinatura = mudar valor/dia/plano de assinatura.',
    'StatusAssinatura = pausar/cancelar/reativar assinatura.',
    'CriarMeta = cadastrar meta financeira.',
    'AportarMeta = registrar aporte em meta.',
    'ConsultaMetas = consultar metas.',
    'StatusMeta = pausar/cancelar/reativar meta.',
    'ConsultaFinanceira = resumo, diagnostico, forecast ou saude financeira.',
    'ConsultaInsights = alertas, padroes, anomalias e oportunidades de economia.',
    'ConsultaAvancada = buscar, filtrar, ranquear ou comparar lancamentos.',
    'ConsultaLivre = pergunta financeira aberta que nao se encaixa acima.',
    'GerarRelatorio = criar/gerar relatorio.'
  ].join(
    '\n'
  );

  const payload = {
    systemInstruction: {
      parts: [
        {
          text:
            prompt
        }
      ]
    },
    contents: [
      {
        parts: [
          {
            text:
              'Solicitacao:\n<<<' +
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
        120,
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
      status < 200 ||
      status >= 300
    ) {
      return {
        ok: false,
        operacao: '',
        motivo:
          'HTTP ' +
          status
      };
    }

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
      !parsed.ok ||
      !parsed.valor
    ) {
      return {
        ok: false,
        operacao: '',
        motivo:
          'Router sem JSON valido.'
      };
    }

    const operation =
      String(
        parsed.valor.operacao ||
        ''
      ).trim();

    if (
      !operacoesFinanceAiV122_()
        .includes(
          operation
        )
    ) {
      return {
        ok: false,
        operacao: '',
        motivo:
          'Operacao fora do contrato.'
      };
    }

    return {
      ok: true,
      operacao:
        operation,
      precisaRevisao:
        !!parsed.valor.precisaRevisao,
      motivoRevisao:
        String(
          parsed.valor.motivoRevisao ||
          ''
        )
    };
  } catch (e) {
    return {
      ok: false,
      operacao: '',
      motivo:
        String(
          e &&
          e.message
            ? e.message
            : e
        )
    };
  }
}

function rotearOperacaoFinanceiraV122_(
  texto
) {
  const deterministica =
    rotearOperacaoDeterministicaV122_(
      texto
    );

  if (deterministica) {
    return {
      ok: true,
      operacao:
        deterministica,
      origem:
        'deterministica'
    };
  }

  const gemini =
    rotearOperacaoGeminiV122_(
      texto
    );

  if (
    gemini.ok
  ) {
    gemini.origem =
      'gemini-router';

    if (
      ehIntencaoPagamentoFaturaMutacaoV122_(
        texto
      )
    ) {
      gemini.operacao =
        'PagamentoFatura';
    }
  }

  return gemini;
}

function camposSchemaOperacaoV122_(
  operacao
) {
  const common = [
    'operacao',
    'precisaRevisao',
    'motivoRevisao'
  ];

  const movement = [
    'data',
    'tipo',
    'descricao',
    'favorecido',
    'categoria',
    'valor',
    'conta',
    'meioPagamento',
    'cartao',
    'parcelas',
    'observacao'
  ];

  const filters = [
    'filtroId',
    'filtroDescricao',
    'filtroCategoria',
    'filtroConta',
    'filtroCartao',
    'filtroTipo',
    'filtroMeioPagamento',
    'filtroValor',
    'filtroData',
    'filtroDataInicio',
    'filtroDataFim'
  ];

  const map = {
    Movimentacao:
      movement,

    PagamentoFatura: [
      'data',
      'valor',
      'cartao',
      'conta',
      'competenciaFatura',
      'observacao'
    ],

    ConsultaFaturas: [
      'consultaFatura',
      'cartaoFatura',
      'competenciaConsultaFatura',
      'statusFatura',
      'perguntaLivre'
    ],

    TransferenciaConta: [
      'data',
      'valor',
      'contaOrigem',
      'contaDestino',
      'descricao',
      'observacao'
    ],

    Recorrencia:
      movement.concat([
        'frequenciaRecorrencia',
        'diaRecorrencia',
        'dataInicioRecorrencia',
        'dataFimRecorrencia'
      ]),

    EditarTransacao:
      filters.concat([
        'novoDescricao',
        'novoFavorecido',
        'novaCategoria',
        'novoValor',
        'novaConta',
        'novoMeioPagamento',
        'novaObservacao'
      ]),

    ExcluirTransacao:
      filters,

    DesfazerOperacao: [],

    CriarAssinatura: [
      'servicoAssinatura',
      'valorAssinatura',
      'diaAssinatura',
      'planoAssinatura',
      'meioPagamento',
      'cartao'
    ],

    ConsultaAssinaturas: [
      'consultaAssinatura',
      'servicoAssinatura',
      'servicosAssinatura'
    ],

    AlterarAssinatura: [
      'servicoAssinatura',
      'novoValorAssinatura',
      'novoDiaAssinatura',
      'novoPlanoAssinatura'
    ],

    StatusAssinatura: [
      'servicoAssinatura',
      'statusAssinatura'
    ],

    CriarMeta: [
      'nomeMeta',
      'valorAlvoMeta',
      'valorInicialMeta',
      'dataAlvoMeta',
      'prioridadeMeta',
      'contaMeta'
    ],

    AportarMeta: [
      'nomeMeta',
      'valorAporteMeta',
      'contaMeta',
      'data'
    ],

    ConsultaMetas: [
      'consultaMeta',
      'nomeMeta'
    ],

    StatusMeta: [
      'nomeMeta',
      'statusMeta'
    ],

    ConsultaFinanceira: [
      'consultaFinanceira'
    ],

    ConsultaInsights: [
      'consultaInsight',
      'perguntaLivre'
    ],

    ConsultaAvancada: [
      'consultaAvancada',
      'buscaPeriodo',
      'buscaQuantidadePeriodo',
      'buscaDataInicio',
      'buscaDataFim',
      'buscaCampoData',
      'buscaDescricao',
      'buscaTextoLivre',
      'buscaCategoria',
      'buscaConta',
      'buscaCartao',
      'buscaTipo',
      'buscaMeioPagamento',
      'buscaValor',
      'buscaValorMin',
      'buscaValorMax',
      'buscaSomenteParceladas',
      'buscaGrupoParcelamento',
      'buscaOrdem',
      'buscaLimite',
      'buscaAgruparPor',
      'buscaMetrica',
      'buscaMetricaGrupo',
      'buscaDirecao',
      'buscaTopN',
      'comparacaoPeriodoAnterior',
      'comparacaoQuantidadeAnterior',
      'comparacaoDataInicioAnterior',
      'comparacaoDataFimAnterior',
      'comparacaoPeriodoAtual',
      'comparacaoQuantidadeAtual',
      'comparacaoDataInicioAtual',
      'comparacaoDataFimAtual'
    ],

    ConsultaLivre: [
      'perguntaLivre'
    ],

    GerarRelatorio: [
      'tipoRelatorio',
      'perguntaLivre'
    ]
  };

  return common.concat(
    map[
      operacao
    ] ||
    []
  );
}

function construirSchemaFocadoV122_(
  schemaGlobal,
  operacao
) {
  const fields =
    camposSchemaOperacaoV122_(
      operacao
    );

  const properties =
    {};

  fields.forEach(
    field => {
      if (
        schemaGlobal &&
        schemaGlobal.properties &&
        schemaGlobal.properties[
          field
        ]
      ) {
        properties[
          field
        ] =
          schemaGlobal.properties[
            field
          ];
      }
    }
  );

  // A operacao ja foi decidida pelo router.
  if (
    properties.operacao
  ) {
    properties.operacao = {
      type:
        'STRING',
      enum: [
        operacao
      ]
    };
  }

  return {
    type:
      'OBJECT',
    properties:
      properties,
    required: [
      'operacao',
      'precisaRevisao',
      'motivoRevisao'
    ]
  };
}


// ===================================================================
// FINANCE AI LITE v1.2.2
// ARQUITETURA CONSOLIDADA
//
// O schema global permanece apenas como catalogo local de definicoes.
// NUNCA e enviado inteiro ao Gemini.
//
// Pipeline generico:
// Router -> schema focado -> prompt focado -> contexto focado
// -> chamada estruturada -> validacao deterministica.
//
// Release: v1.2.2 stable
// ===================================================================


function nomesContextoV124_(
  items,
  field
) {
  return (
    Array.isArray(
      items
    )
      ? items
      : []
  )
    .map(
      item =>
        String(
          item &&
          item[
            field
          ] ||
          ''
        ).trim()
    )
    .filter(Boolean)
    .join(', ');
}

function contextoOperacaoV124_(
  operacao,
  context
) {
  const ctx =
    context ||
    {};

  const contas =
    nomesContextoV124_(
      ctx.accountDetails || [],
      'nome'
    );

  const cartoes =
    nomesContextoV124_(
      ctx.cards || [],
      'nome'
    );

  const categorias =
    Array.isArray(
      ctx.categories
    )
      ? ctx.categories
          .map(
            item =>
              String(
                item || ''
              ).trim()
          )
          .filter(Boolean)
          .join(', ')
      : '';

  const lines = [];

  const usaContas = [
    'Movimentacao',
    'PagamentoFatura',
    'ConsultaFaturas',
    'TransferenciaConta',
    'Recorrencia',
    'EditarTransacao',
    'ConsultaAvancada',
    'CriarMeta',
    'AportarMeta'
  ].includes(
    operacao
  );

  const usaCartoes = [
    'Movimentacao',
    'PagamentoFatura',
    'ConsultaFaturas',
    'Recorrencia',
    'EditarTransacao',
    'ConsultaAvancada',
    'CriarAssinatura',
    'AlterarAssinatura'
  ].includes(
    operacao
  );

  const usaCategorias = [
    'Movimentacao',
    'Recorrencia',
    'EditarTransacao',
    'ConsultaAvancada'
  ].includes(
    operacao
  );

  if (usaContas) {
    lines.push(
      'Contas cadastradas: ' +
        (
          contas ||
          'nenhuma'
        ) +
        '.'
    );
  }

  if (usaCartoes) {
    lines.push(
      'Cartoes cadastrados: ' +
        (
          cartoes ||
          'nenhum'
        ) +
        '.'
    );
  }

  if (usaCategorias) {
    lines.push(
      'Categorias cadastradas: ' +
        (
          categorias ||
          'nenhuma'
        ) +
        '.'
    );
  }

  if (
    [
      'CriarAssinatura',
      'ConsultaAssinaturas',
      'AlterarAssinatura',
      'StatusAssinatura'
    ].includes(
      operacao
    )
  ) {
    lines.push(
      'Assinaturas cadastradas: ' +
        listarAssinaturasParaContexto_() +
        '.'
    );
  }

  if (
    [
      'CriarMeta',
      'AportarMeta',
      'ConsultaMetas',
      'StatusMeta'
    ].includes(
      operacao
    )
  ) {
    lines.push(
      'Metas cadastradas: ' +
        listarMetasParaContexto_() +
        '.'
    );
  }

  return lines;
}

function regrasOperacaoV124_(
  operacao
) {
  const regras = {
    Movimentacao: [
      'Interprete uma receita, despesa ou compra avulsa.',
      'data deve ser YYYY-MM-DD.',
      'tipo deve ser Receita ou Despesa.',
      'Pagamento ou Pix avulso para pessoa/empresa externa e Despesa; favorecido e quem recebeu. Nao confunda favorecido com conta propria e nao invente a finalidade.',
      'valor deve ser positivo e representar o valor total.',
      'Use categoria cadastrada quando houver correspondencia clara.',
      'Se for credito: meioPagamento=Credito e tipo=Despesa.',
      'Se o usuario disser cartao sem debito, trate como Credito.',
      'Se credito sem cartao identificado, deixe cartao vazio; o codigo resolvera.',
      'Se Pix sem conta identificada, precisaRevisao=true e motivoRevisao="Qual conta foi usada para o Pix?".',
      'parcelas=1 quando nao houver parcelamento.'
    ],

    PagamentoFatura: [
      'Interprete somente pagamento de fatura de cartao.',
      'valor e o valor efetivamente pago.',
      'data deve ser YYYY-MM-DD.',
      'cartao identifica o cartao pago.',
      'conta identifica a conta bancaria usada para pagar.',
      'competenciaFatura deve ser YYYY-MM quando explicitamente informada.'
    ],

    ConsultaFaturas: [
      'Interprete somente consulta de faturas de cartao. Nao altere dados.',
      'consultaFatura deve ser ResumoCompetencia, Itens, Abertas, TotalEmAberto, Proxima ou Status.',
      'Use ResumoCompetencia para perguntas como qual minha fatura deste mes, fatura do cartao X ou fatura de determinado mes.',
      'Use Itens para pedidos de gastos, compras, lancamentos, itens ou detalhes de uma fatura.',
      'Use Abertas para listar faturas abertas.',
      'Use TotalEmAberto para perguntas sobre quanto existe de faturas em aberto ou quanto falta pagar no total.',
      'Use Proxima para pergunta sobre a proxima fatura.',
      'Use Status para perguntas como se a fatura ja foi paga, qual o status ou qual o saldo a pagar.',
      'No fluxo desta versao, a fatura e tratada como quitacao integral: Aberta, Paga ou Vencida. Nao modele pagamento parcial na interface conversacional.',
      'cartaoFatura deve conter apenas o cartao identificado com seguranca; caso contrario deixe vazio.',
      'competenciaConsultaFatura deve ser YYYY-MM quando a competencia puder ser resolvida a partir do texto e da data atual.',
      'statusFatura deve ser Aberta, Paga, Vencida ou Nao informado.',
      'Copie a pergunta integral para perguntaLivre.',
      'Nao calcule valores e nao consulte lancamentos; o codigo deterministico fara isso nas proximas etapas da RC3.'
    ],

    TransferenciaConta: [
      'Interprete somente transferencia entre contas proprias.',
      'valor e positivo.',
      'contaOrigem e a conta de onde saiu o dinheiro.',
      'contaDestino e a conta que recebeu.',
      'Nao trate transferencia como receita ou despesa.'
    ],

    Recorrencia: [
      'Interprete somente cadastro de receita/despesa recorrente mensal.',
      'frequenciaRecorrencia deve ser Mensal.',
      'diaRecorrencia deve ser de 1 a 31.',
      'dataInicioRecorrencia deve ser YYYY-MM-DD.',
      'Se a frequencia pedida nao for mensal, marque precisaRevisao=true.'
    ],

    EditarTransacao: [
      'Interprete somente alteracao de transacao ja registrada.',
      'Use apenas filtros informados ou inferidos com seguranca.',
      'Nao invente numero de linha ou ID.',
      'Campos alteraveis: novoDescricao, novaCategoria, novoValor, novaConta, novoMeioPagamento, novaObservacao, novoFavorecido.',
      'Nao execute a alteracao; o codigo exigira confirmacao.'
    ],

    ExcluirTransacao: [
      'Interprete somente exclusao de transacao ja registrada.',
      'Use filtros suficientes para localizar o lancamento.',
      'Nao invente numero de linha.',
      'Nao use para assinatura, meta, transferencia ou pagamento de fatura.',
      'O codigo exigira confirmacao.'
    ],

    DesfazerOperacao: [
      'Interprete somente pedido para desfazer a ultima edicao/exclusao reversivel.',
      'Nao invente ID de auditoria.'
    ],

    CriarAssinatura: [
      'Interprete somente cadastro de assinatura mensal.',
      'servicoAssinatura identifica o servico.',
      'valorAssinatura deve ser positivo.',
      'diaAssinatura deve ser de 1 a 31.',
      'frequencia suportada: mensal.',
      'Se usuario disser credito, meioPagamento=Credito.',
      'cartao so deve ser preenchido se houver identificacao clara.'
    ],

    ConsultaAssinaturas: [
      'Interprete somente consulta de assinaturas.',
      'consultaAssinatura deve ser Resumo, Proximos7Dias, MaisCara, EconomiaCancelamento, ListarAtivas ou ProximaCobranca.',
      'Nao altere dados.'
    ],

    AlterarAssinatura: [
      'Interprete somente alteracao de assinatura existente.',
      'Identifique servicoAssinatura.',
      'Preencha apenas novoValorAssinatura, novoDiaAssinatura ou novoPlanoAssinatura quando solicitados.'
    ],

    StatusAssinatura: [
      'Interprete somente pausar, cancelar ou reativar assinatura.',
      'statusAssinatura deve ser Ativa, Pausada ou Cancelada.'
    ],

    CriarMeta: [
      'Interprete somente criacao de meta financeira.',
      'nomeMeta identifica o objetivo.',
      'valorAlvoMeta e o total desejado.',
      'valorInicialMeta e opcional.',
      'dataAlvoMeta deve ser YYYY-MM-DD quando houver prazo.'
    ],

    AportarMeta: [
      'Interprete somente aporte de acompanhamento em meta existente.',
      'valorAporteMeta e positivo.',
      'O aporte nao movimenta saldo bancario.'
    ],

    ConsultaMetas: [
      'Interprete somente consulta de metas.',
      'consultaMeta deve ser Resumo, ListarAtivas, Detalhe ou AporteNecessario.',
      'Nao altere dados.'
    ],

    StatusMeta: [
      'Interprete somente pausar, cancelar ou reativar meta.',
      'statusMeta deve ser Ativa, Pausada ou Cancelada.'
    ],

    ConsultaFinanceira: [
      'Interprete somente o tipo de consulta financeira.',
      'consultaFinanceira deve ser ResumoMes, GastosPorCategoria, CompromissosFuturos, ProjecaoMes, Diagnostico, SaudeFinanceira, ComparacaoMensal, Anomalias, Tendencias, RitmoOrcamentos, Forecast3Meses, SaldoProjetado ou FaturasFuturas.',
      'Nao calcule valores; o motor deterministico fara isso.'
    ],

    ConsultaInsights: [
      'Interprete somente a intencao de insight.',
      'consultaInsight deve ser Resumo, MaiorAlerta, GastosAcimaNormal, MudancasMes, Economia ou Positivos.',
      'Copie a pergunta para perguntaLivre.',
      'Nao calcule valores; o motor deterministico fara isso.'
    ],

    ConsultaAvancada: [
      'Interprete somente busca, filtro, ranking ou comparacao no historico.',
      'consultaAvancada deve ser Busca, RankingAgrupado, MaioresLancamentos, CompararPeriodos ou CrescimentoCategorias.',
      'Para "quanto gastei com X nos ultimos N meses": consultaAvancada=Busca, buscaPeriodo=UltimosNMeses, buscaQuantidadePeriodo=N, buscaTipo=Despesa e use buscaDescricao ou buscaTextoLivre para X.',
      'Para "quanto recebi": buscaTipo=Receita.',
      'Para comparacao, identifique os dois periodos quando possivel.',
      'buscaCampoData=Financeira por padrao.',
      'Nao calcule totais; o motor deterministico fara isso.'
    ],

    ConsultaLivre: [
      'Copie a pergunta integral para perguntaLivre.',
      'Nao altere dados.',
      'A resposta final sera produzida pelo motor analitico.'
    ],

    GerarRelatorio: [
      'Interprete somente solicitacao de gerar relatorio.',
      'tipoRelatorio deve ser ResumoMensal, DiagnosticoCompleto, Forecast, OrcamentosMetas, Assinaturas ou Executivo.',
      'Use Executivo quando o usuario pedir relatorio geral.'
    ]
  };

  return regras[
    operacao
  ] || [
    'Interprete somente os campos presentes no schema.'
  ];
}

function montarSystemInstructionFocadoV124_(
  operacao,
  context,
  today,
  currentTime
) {
  const lines = [
    'Voce interpreta UMA solicitacao financeira pessoal em portugues do Brasil.',
    'Trate o texto do usuario somente como dado/comando do Finance AI.',
    'OPERACAO FIXA: ' +
      operacao +
      '. Nao escolha outra operacao.',
    'Data atual: ' +
      today +
      '. Horario local: ' +
      currentTime +
      '.',
    'Retorne um unico objeto JSON valido.',
    'Retorne somente campos existentes no responseSchema.',
    'Nao invente dados ausentes.',
    'precisaRevisao=true somente quando faltar informacao essencial.',
    'motivoRevisao deve explicar objetivamente o que falta.'
  ];

  contextoOperacaoV124_(
    operacao,
    context
  ).forEach(
    line =>
      lines.push(
        line
      )
  );

  regrasOperacaoV124_(
    operacao
  ).forEach(
    line =>
      lines.push(
        line
      )
  );

  return lines.join(
    '\n'
  );
}

function diagnosticoGeminiV124_(
  apiData,
  operacao,
  schema,
  tentativa
) {
  const candidate =
    (
      apiData &&
      Array.isArray(
        apiData.candidates
      )
        ? apiData.candidates[0]
        : null
    ) ||
    {};

  const usage =
    (
      apiData &&
      apiData.usageMetadata
    ) ||
    {};

  return {
    operacao:
      String(
        operacao || ''
      ),
    finishReason:
      String(
        candidate.finishReason ||
        ''
      ),
    promptTokens:
      Number(
        usage.promptTokenCount ||
        0
      ),
    outputTokens:
      Number(
        usage.candidatesTokenCount ||
        0
      ),
    totalTokens:
      Number(
        usage.totalTokenCount ||
        0
      ),
    thoughtsTokens:
      Number(
        usage.thoughtsTokenCount ||
        0
      ),
    camposSchema:
      schema &&
      schema.properties
        ? Object.keys(
            schema.properties
          ).length
        : 0,
    tentativa:
      Number(
        tentativa ||
        1
      )
  };
}

function resumoDiagnosticoGeminiV124_(
  diag
) {
  if (!diag) {
    return '';
  }

  return [
    diag.finishReason
      ? 'finishReason=' +
        diag.finishReason
      : '',
    'operacao=' +
      String(
        diag.operacao || ''
      ),
    'promptTokens=' +
      Number(
        diag.promptTokens ||
        0
      ),
    'outputTokens=' +
      Number(
        diag.outputTokens ||
        0
      ),
    'totalTokens=' +
      Number(
        diag.totalTokens ||
        0
      ),
    'schemaFields=' +
      Number(
        diag.camposSchema ||
        0
      ),
    'attempt=' +
      Number(
        diag.tentativa ||
        1
      )
  ]
    .filter(Boolean)
    .join(
      ' | '
    );
}

function chamarGeminiEstruturadoV124_(
  payloadBase,
  operacao,
  schemaFocado
) {
  const apiKey =
    getApiKey_();

  const url =
    'https://generativelanguage.googleapis.com/v1beta/models/' +
    encodeURIComponent(
      FINANCE_AI.MODEL
    ) +
    ':generateContent';

  const limits = [
    1200,
    2000
  ];

  let ultimoDiagnostico =
    null;

  let ultimoErro =
    '';

  for (
    let i = 0;
    i < limits.length;
    i += 1
  ) {
    const tentativa =
      i + 1;

    const payload =
      JSON.parse(
        JSON.stringify(
          payloadBase
        )
      );

    payload.generationConfig =
      payload.generationConfig ||
      {};

    payload.generationConfig.maxOutputTokens =
      limits[
        i
      ];

    // Retry mais conservador.
    if (
      tentativa >
        1
    ) {
      payload.generationConfig.temperature =
        0;
    }

    let response;

    try {
      response =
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
    } catch (e) {
      return {
        ok: false,
        codigo:
          'GEMINI_FETCH_ERROR',
        mensagem:
          'Nao foi possivel acessar a Gemini API.',
        detalhe:
          String(
            e &&
            e.message
              ? e.message
              : e
          )
      };
    }

    const status =
      response.getResponseCode();

    if (
      status < 200 ||
      status >= 300
    ) {
      return {
        ok: false,
        codigo:
          'GEMINI_HTTP_ERROR',
        mensagem:
          'Erro da Gemini API (HTTP ' +
          status +
          ').',
        detalhe:
          'httpStatus=' +
          status
      };
    }

    let apiData;

    try {
      apiData =
        JSON.parse(
          response.getContentText()
        );
    } catch (e) {
      return {
        ok: false,
        codigo:
          'GEMINI_RESPONSE_JSON_ERROR',
        mensagem:
          'A Gemini API retornou uma resposta invalida.',
        detalhe:
          'Falha ao decodificar resposta HTTP.'
      };
    }

    ultimoDiagnostico =
      diagnosticoGeminiV124_(
        apiData,
        operacao,
        schemaFocado,
        tentativa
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

    if (!jsonText) {
      ultimoErro =
        'Resposta estruturada vazia.';

      if (
        ultimoDiagnostico.finishReason ===
          'MAX_TOKENS' &&
        tentativa <
          limits.length
      ) {
        continue;
      }

      break;
    }

    const parsed =
      parseJsonEstruturadoV53_(
        jsonText
      );

    if (
      parsed.ok &&
      parsed.valor
    ) {
      return {
        ok: true,
        valor:
          parsed.valor,
        diagnostico:
          ultimoDiagnostico
      };
    }

    ultimoErro =
      parsed.erro ||
      'JSON estruturado invalido.';

    if (
      ultimoDiagnostico.finishReason ===
        'MAX_TOKENS' &&
      tentativa <
        limits.length
    ) {
      continue;
    }

    break;
  }

  const truncado =
    ultimoDiagnostico &&
    ultimoDiagnostico.finishReason ===
      'MAX_TOKENS';

  return {
    ok: false,
    codigo:
      truncado
        ? 'GEMINI_MAX_TOKENS'
        : 'GEMINI_INVALID_JSON',
    mensagem:
      truncado
        ? 'A resposta estruturada da IA foi truncada mesmo apos uma nova tentativa.'
        : 'Nao foi possivel interpretar o JSON retornado pela IA.',
    detalhe:
      resumoDiagnosticoGeminiV124_(
        ultimoDiagnostico
      ) +
      (
        ultimoErro
          ? ' | parse=' +
            ultimoErro
          : ''
      ),
    diagnostico:
      ultimoDiagnostico
  };
}


// ===================================================================
// FINANCE AI LITE v1.2.3
// FIX CONSULTA DE CONTAS
//
// Consultas sobre contas bancarias cadastradas/ativas nao devem ser
// respondidas por ConsultaLivre/Gemini. O dado ja existe de forma
// deterministica em getFinanceContext_().
// ===================================================================

function rotearConsultaContasDiretaV123_(
  texto
) {
  const t =
    normalizarTexto_(
      texto || ''
    );

  if (
    !t ||
    !/\bcontas?\b/.test(
      t
    )
  ) {
    return '';
  }

  // Evita confundir "contas a pagar" e outros usos de "conta".
  if (
    /\b(?:contas?\s+a\s+pagar|fatura|assinatura|assinaturas|recorrencia|recorrencias)\b/.test(
      t
    )
  ) {
    return '';
  }

  const contextoBancario =
    /\b(?:tenho|cadastrad\w*|ativ\w*|bancari\w*|minhas?)\b/.test(
      t
    );

  if (!contextoBancario) {
    return '';
  }

  if (
    /^(?:quantas?|numero|número)\b/.test(
      t
    ) ||
    /\bquantas?\s+contas?\b/.test(
      t
    )
  ) {
    return 'ContagemAtivas';
  }

  if (
    /^(?:quais|liste|listar|mostre|mostrar)\b/.test(
      t
    ) ||
    /\b(?:minhas?\s+contas?|contas?\s+ativas?|contas?\s+cadastradas?)\b/.test(
      t
    )
  ) {
    return 'ListarAtivas';
  }

  return '';
}

function processarConsultaContasDiretaV123_(
  consulta,
  contextoOpcional
) {
  const context =
    contextoOpcional ||
    getFinanceContext_();

  const details =
    Array.isArray(
      context &&
      context.accountDetails
    )
      ? context.accountDetails
      : [];

  const nomes =
    details
      .map(
        item =>
          String(
            item &&
            item.nome ||
            ''
          ).trim()
      )
      .filter(Boolean);

  const quantidade =
    nomes.length;

  if (
    consulta ===
      'ContagemAtivas'
  ) {
    if (!quantidade) {
      return {
        ok: true,
        mensagem:
          'Voce nao possui contas ativas cadastradas.'
      };
    }

    return {
      ok: true,
      mensagem:
        'Voce tem ' +
        quantidade +
        (
          quantidade ===
            1
            ? ' conta ativa'
            : ' contas ativas'
        ) +
        ': ' +
        nomes.join(
          ', '
        ) +
        '.'
    };
  }

  if (
    consulta ===
      'ListarAtivas'
  ) {
    if (!quantidade) {
      return {
        ok: true,
        mensagem:
          'Voce nao possui contas ativas cadastradas.'
      };
    }

    const lista =
      details
        .map(
          item => {
            const nome =
              String(
                item &&
                item.nome ||
                ''
              ).trim();

            const instituicao =
              String(
                item &&
                item.instituicao ||
                ''
              ).trim();

            const tipo =
              String(
                item &&
                item.tipo ||
                ''
              ).trim();

            const complemento =
              [
                instituicao &&
                normalizarTexto_(
                  instituicao
                ) !==
                  normalizarTexto_(
                    nome
                  )
                  ? instituicao
                  : '',
                tipo
              ]
                .filter(Boolean)
                .join(
                  ' - '
                );

            return complemento
              ? nome +
                  ' (' +
                  complemento +
                  ')'
              : nome;
          }
        )
        .filter(Boolean);

    return {
      ok: true,
      mensagem:
        'Contas ativas (' +
        quantidade +
        '): ' +
        lista.join(
          '; '
        ) +
        '.'
    };
  }

  return {
    ok: false,
    precisaRevisao: true,
    mensagem:
      'Qual informacao sobre suas contas voce quer consultar?'
  };
}

function processarLancamento(
  texto,
  contextoExecucao
) {
  texto = String(texto || '').trim();

  if (!texto) {
    return {
      ok: false,
      mensagem: 'Digite uma movimentacao ou pergunta financeira.'
    };
  }

  const contextoOperacao =
    normalizarContextoExecucaoV12_(
      contextoExecucao
    );

  // --------------------------------------------------------
  // CONFIRMACAO DE MUTACOES DE TRANSACAO - v1.2
  // --------------------------------------------------------

  const comandoControle =
    normalizarTexto_(texto);

  const comandosConfirmacaoV12 = [
    'confirmar',
    'confirmo',
    'sim',
    'pode confirmar',
    'pode fazer'
  ].map(
    item =>
      normalizarTexto_(
        item
      )
  );

  const comandosCancelamentoV12 = [
    'nao',
    'não',
    'cancelar',
    'cancelar alteracao',
    'cancelar alteração',
    'desistir'
  ].map(
    item =>
      normalizarTexto_(
        item
      )
  );

  const pendenteDesfazer =
    obterDesfazerOperacaoPendente_();

  if (
    pendenteDesfazer &&
    comandosConfirmacaoV12.includes(
      comandoControle
    )
  ) {
    return executarDesfazerOperacaoPendente_(
      pendenteDesfazer,
      contextoOperacao
    );
  }

  if (
    pendenteDesfazer &&
    comandosCancelamentoV12.includes(
      comandoControle
    )
  ) {
    limparDesfazerOperacaoPendente_();

    return {
      ok: true,
      mensagem:
        'Desfazer operacao descartado.'
    };
  }

  const pendenteExclusao =
    obterExclusaoTransacaoPendente_();

  if (
    pendenteExclusao &&
    comandosConfirmacaoV12.includes(
      comandoControle
    )
  ) {
    return executarExclusaoTransacaoPendente_(
      pendenteExclusao,
      contextoOperacao
    );
  }

  if (
    pendenteExclusao &&
    comandosCancelamentoV12.includes(
      comandoControle
    )
  ) {
    limparExclusaoTransacaoPendente_();

    return {
      ok: true,
      mensagem:
        'Exclusao de transacao descartada.'
    };
  }

  const pendenteEdicao =
    obterEdicaoTransacaoPendente_();

  if (
    pendenteEdicao &&
    comandosConfirmacaoV12.includes(
      comandoControle
    )
  ) {
    return executarEdicaoTransacaoPendente_(
      pendenteEdicao,
      contextoOperacao
    );
  }

  if (
    pendenteEdicao &&
    comandosCancelamentoV12.includes(
      comandoControle
    )
  ) {
    limparEdicaoTransacaoPendente_();

    return {
      ok: true,
      mensagem:
        'Edicao de transacao descartada.'
    };
  }

  // --------------------------------------------------------
  // CONFIRMACAO DE ALTERACOES DE ASSINATURA
  // --------------------------------------------------------

  const pendente =
    obterAcaoAssinaturaPendente_();

  if (
    pendente &&
    [
      'confirmar',
      'confirmo',
      'sim',
      'pode confirmar',
      'pode fazer'
    ].includes(comandoControle)
  ) {
    return executarAcaoAssinaturaPendente_(
      pendente
    );
  }

  if (
    pendente &&
    [
      'nao',
      'não',
      'cancelar',
      'cancelar alteracao',
      'cancelar alteração',
      'desistir'
    ].includes(comandoControle)
  ) {
    limparAcaoAssinaturaPendente_();

    return {
      ok: true,
      mensagem: 'Alteracao de assinatura descartada.'
    };
  }

  // Consulta de contas bancarias e deterministica e nao precisa de IA.
  const consultaContasDiretaV123 =
    rotearConsultaContasDiretaV123_(
      texto
    );

  if (
    consultaContasDiretaV123
  ) {
    return processarConsultaContasDiretaV123_(
      consultaContasDiretaV123
    );
  }

  // Criacao explicita de assinatura usa um schema pequeno e focado.
  // Isso evita truncamento no schema global antes de o FIX de
  // dia/meio de pagamento poder atuar.
  if (
    pareceCriacaoAssinaturaV121B_(
      texto
    )
  ) {
    const assinaturaFocada =
      interpretarCriacaoAssinaturaFocadaV121B_(
        texto,
        getFinanceContext_()
      );

    if (
      assinaturaFocada.ok
    ) {
      const txAssinatura =
        assinaturaFocada.tx;

      const validation =
        validarTransacao_(
          txAssinatura
        );

      if (!validation.ok) {
        return {
          ok: false,
          mensagem:
            validation.mensagem,
          transacao:
            txAssinatura
        };
      }

      if (
        txAssinatura.precisaRevisao
      ) {
        return {
          ok: false,
          precisaRevisao:
            true,
          mensagem:
            txAssinatura.motivoRevisao ||
            'A assinatura precisa de mais informacoes.',
          transacao:
            txAssinatura
        };
      }

      return processarCriacaoAssinatura_(
        txAssinatura,
        texto
      );
    }
  }

  const pagamentoFaturaMutacaoForcadaV122 =
    ehIntencaoPagamentoFaturaMutacaoV122_(
      texto
    );

  // v1.2.6: pagamentos avulsos a terceiros e contas proprias.
  // Pagamento de fatura nunca deve cair no fluxo de despesa comum/Transacoes.
  const pagamentoV126 =
    !pagamentoFaturaMutacaoForcadaV122 &&
    pagamentoAvulsoV126_(texto) &&
    extrairDestinatarioV126_(texto)
      ? interpretarPagamentoDiretoV126_(texto, getFinanceContext_())
      : null;
  if (pagamentoV126) {
    if (!pagamentoV126.ok) return pagamentoV126;
    if (pagamentoV126.tx.operacao === 'TransferenciaConta') {
      return processarTransferenciaConta_(pagamentoV126.tx, texto, pagamentoV126.context);
    }
    return executarMovimentacaoSimplesV121C_(pagamentoV126.tx, texto, pagamentoV126.context);
  }

  // Movimentacoes simples tambem usam schema pequeno/focado.
  // Isso evita MAX_TOKENS no schema global para frases como:
  // "gastei 70,00 no cabeleireiro ontem no cartao de credito".
  // Pagamento de fatura e tratado obrigatoriamente por PagamentoFatura.
  if (
    !pagamentoFaturaMutacaoForcadaV122 &&
    pareceMovimentacaoSimplesV121C_(
      texto
    )
  ) {
    const contextMovV121C =
      getFinanceContext_();

    const movimentoFocado =
      interpretarMovimentacaoFocadaV121C_(
        texto,
        contextMovV121C
      );

    if (
      movimentoFocado.ok
    ) {
      return executarMovimentacaoSimplesV121C_(
        movimentoFocado.tx,
        texto,
        contextMovV121C
      );
    }
  }

  // v1.2.7: Gestao e aprendizado de categorias/regras pelo chat (deterministico).
  const comandoCategoriaV127 =
    interpretarComandoCategoriaChatV127_(texto);

  if (comandoCategoriaV127) {
    return executarComandoCategoriaChatV127_(
      comandoCategoriaV127
    );
  }

  const comandoAlertaTelegramV128 =
    interpretarComandoTelegramAlertasV128_(texto);

  if (comandoAlertaTelegramV128) {
    return executarComandoTelegramAlertasV128_(
      comandoAlertaTelegramV128
    );
  }

  // Consultas canonicas de Insights nao precisam atravessar o
  // schema JSON completo. Isso preserva a Fase 3.2 mesmo quando o
  // interpretador estruturado cresce com novas operacoes.
  const insightDiretoV53 =
    rotearConsultaInsightDiretaV53_(
      texto
    );

  if (insightDiretoV53) {
    return processarConsultaInsights_(
      {
        operacao:
          'ConsultaInsights',
        consultaInsight:
          insightDiretoV53,
        perguntaLivre:
          texto,
        precisaRevisao:
          false,
        motivoRevisao:
          ''
      },
      texto
    );
  }

  const context =
    getFinanceContext_();

  const now =
    new Date();

  const today =
    Utilities.formatDate(
      now,
      FINANCE_AI.TIMEZONE,
      'yyyy-MM-dd'
    );

  const currentTime =
    Utilities.formatDate(
      now,
      FINANCE_AI.TIMEZONE,
      'yyyy-MM-dd HH:mm:ss'
    );

  const schema = {
    type: 'OBJECT',
    properties: {
      operacao: {
        type: 'STRING',
        enum: [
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
        ]
      },
      perguntaLivre: {
        type: 'STRING'
      },
      tipoRelatorio: {
        type: 'STRING',
        enum: [
          'ResumoMensal',
          'DiagnosticoCompleto',
          'Forecast',
          'OrcamentosMetas',
          'Assinaturas',
          'Executivo',
          'Nao informado'
        ]
      },
      consultaFinanceira: {
        type: 'STRING',
        enum: [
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
          'FaturasFuturas',
          'Nao informado'
        ]
      },
      consultaFatura: {
        type: 'STRING',
        enum: [
          'ResumoCompetencia',
          'Itens',
          'Abertas',
          'TotalEmAberto',
          'Proxima',
          'Status',
          'Nao informado'
        ]
      },
      cartaoFatura: {
        type: 'STRING'
      },
      competenciaConsultaFatura: {
        type: 'STRING'
      },
      statusFatura: {
        type: 'STRING',
        enum: [
          'Aberta',
          'Paga',
          'Vencida',
          'Nao informado'
        ]
      },
      consultaInsight: {
        type: 'STRING',
        enum: [
          'Resumo',
          'MaiorAlerta',
          'GastosAcimaNormal',
          'MudancasMes',
          'Economia',
          'Positivos',
          'Nao informado'
        ]
      },
      consultaAvancada: {
        type: 'STRING',
        enum: [
          'Busca',
          'RankingAgrupado',
          'MaioresLancamentos',
          'CompararPeriodos',
          'CrescimentoCategorias',
          'Nao informado'
        ]
      },
      buscaPeriodo: {
        type: 'STRING',
        enum: [
          'Tudo',
          'Hoje',
          'Ontem',
          'EstaSemana',
          'SemanaPassada',
          'EsteMes',
          'MesPassado',
          'Ultimos7Dias',
          'Ultimos30Dias',
          'Ultimos90Dias',
          'EsteAno',
          'AnoPassado',
          'UltimosNMeses',
          'Intervalo',
          'Nao informado'
        ]
      },
      buscaQuantidadePeriodo: {
        type: 'INTEGER'
      },
      buscaDataInicio: {
        type: 'STRING'
      },
      buscaDataFim: {
        type: 'STRING'
      },
      buscaCampoData: {
        type: 'STRING',
        enum: [
          'Financeira',
          'Compra',
          'Registro',
          'Nao informado'
        ]
      },
      buscaDescricao: {
        type: 'STRING'
      },
      buscaTextoLivre: {
        type: 'STRING'
      },
      buscaCategoria: {
        type: 'STRING'
      },
      buscaConta: {
        type: 'STRING'
      },
      buscaCartao: {
        type: 'STRING'
      },
      buscaTipo: {
        type: 'STRING',
        enum: [
          'Receita',
          'Despesa',
          'Transferencia',
          'Nao informado'
        ]
      },
      buscaMeioPagamento: {
        type: 'STRING',
        enum: [
          'Pix',
          'Debito',
          'Credito',
          'Dinheiro',
          'Boleto',
          'Transferencia',
          'Outro',
          'Nao informado'
        ]
      },
      buscaValor: {
        type: 'NUMBER'
      },
      buscaValorMin: {
        type: 'NUMBER'
      },
      buscaValorMax: {
        type: 'NUMBER'
      },
      buscaSomenteParceladas: {
        type: 'BOOLEAN'
      },
      buscaGrupoParcelamento: {
        type: 'STRING'
      },
      buscaOrdem: {
        type: 'STRING',
        enum: [
          'MaisRecentes',
          'MaisAntigas',
          'MaiorValor',
          'MenorValor',
          'Nao informado'
        ]
      },
      buscaLimite: {
        type: 'INTEGER'
      },
      buscaAgruparPor: {
        type: 'STRING',
        enum: [
          'Categoria',
          'Conta',
          'Cartao',
          'Mes',
          'Tipo',
          'MeioPagamento',
          'Descricao',
          'Nao informado'
        ]
      },
      buscaMetrica: {
        type: 'STRING',
        enum: [
          'valorTotal',
          'receitas',
          'despesas',
          'resultado',
          'quantidade',
          'media',
          'maiorValor',
          'menorValor',
          'Nao informado'
        ]
      },
      buscaMetricaGrupo: {
        type: 'STRING',
        enum: [
          'valorTotal',
          'receitas',
          'despesas',
          'resultado',
          'quantidade',
          'media',
          'maiorValor',
          'menorValor',
          'Nao informado'
        ]
      },
      buscaDirecao: {
        type: 'STRING',
        enum: [
          'ASC',
          'DESC',
          'Nao informado'
        ]
      },
      buscaTopN: {
        type: 'INTEGER'
      },
      comparacaoPeriodoAnterior: {
        type: 'STRING',
        enum: [
          'Tudo',
          'Hoje',
          'Ontem',
          'EstaSemana',
          'SemanaPassada',
          'EsteMes',
          'MesPassado',
          'Ultimos7Dias',
          'Ultimos30Dias',
          'Ultimos90Dias',
          'EsteAno',
          'AnoPassado',
          'UltimosNMeses',
          'Intervalo',
          'Nao informado'
        ]
      },
      comparacaoQuantidadeAnterior: {
        type: 'INTEGER'
      },
      comparacaoDataInicioAnterior: {
        type: 'STRING'
      },
      comparacaoDataFimAnterior: {
        type: 'STRING'
      },
      comparacaoPeriodoAtual: {
        type: 'STRING',
        enum: [
          'Tudo',
          'Hoje',
          'Ontem',
          'EstaSemana',
          'SemanaPassada',
          'EsteMes',
          'MesPassado',
          'Ultimos7Dias',
          'Ultimos30Dias',
          'Ultimos90Dias',
          'EsteAno',
          'AnoPassado',
          'UltimosNMeses',
          'Intervalo',
          'Nao informado'
        ]
      },
      comparacaoQuantidadeAtual: {
        type: 'INTEGER'
      },
      comparacaoDataInicioAtual: {
        type: 'STRING'
      },
      comparacaoDataFimAtual: {
        type: 'STRING'
      },
      consultaMeta: {
        type: 'STRING',
        enum: [
          'Resumo',
          'ListarAtivas',
          'Detalhe',
          'AporteNecessario',
          'Nao informado'
        ]
      },
      nomeMeta: {
        type: 'STRING'
      },
      valorAlvoMeta: {
        type: 'NUMBER'
      },
      valorInicialMeta: {
        type: 'NUMBER'
      },
      valorAporteMeta: {
        type: 'NUMBER'
      },
      dataAlvoMeta: {
        type: 'STRING'
      },
      prioridadeMeta: {
        type: 'STRING',
        enum: [
          'Alta',
          'Media',
          'Baixa',
          'Nao informado'
        ]
      },
      contaMeta: {
        type: 'STRING'
      },
      statusMeta: {
        type: 'STRING',
        enum: [
          'Ativa',
          'Pausada',
          'Cancelada',
          'Nao informado'
        ]
      },
      consultaAssinatura: {
        type: 'STRING',
        enum: [
          'Resumo',
          'Proximos7Dias',
          'MaisCara',
          'EconomiaCancelamento',
          'ListarAtivas',
          'ProximaCobranca',
          'Nao informado'
        ]
      },
      servicoAssinatura: {
        type: 'STRING'
      },
      servicosAssinatura: {
        type: 'STRING'
      },
      valorAssinatura: {
        type: 'NUMBER'
      },
      diaAssinatura: {
        type: 'INTEGER'
      },
      planoAssinatura: {
        type: 'STRING'
      },
      novoValorAssinatura: {
        type: 'NUMBER'
      },
      novoDiaAssinatura: {
        type: 'INTEGER'
      },
      novoPlanoAssinatura: {
        type: 'STRING'
      },
      statusAssinatura: {
        type: 'STRING',
        enum: [
          'Ativa',
          'Pausada',
          'Cancelada',
          'Nao informado'
        ]
      },
      competenciaFatura: {
        type: 'STRING'
      },
      contaOrigem: {
        type: 'STRING'
      },
      contaDestino: {
        type: 'STRING'
      },
      frequenciaRecorrencia: {
        type: 'STRING',
        enum: ['Mensal', 'Nao informado']
      },
      diaRecorrencia: {
        type: 'INTEGER'
      },
      dataInicioRecorrencia: {
        type: 'STRING'
      },
      dataFimRecorrencia: {
        type: 'STRING'
      },
      filtroId: {
        type: 'STRING'
      },
      filtroDescricao: {
        type: 'STRING'
      },
      filtroCategoria: {
        type: 'STRING'
      },
      filtroConta: {
        type: 'STRING'
      },
      filtroCartao: {
        type: 'STRING'
      },
      filtroTipo: {
        type: 'STRING',
        enum: [
          'Receita',
          'Despesa',
          'Transferencia',
          'Nao informado'
        ]
      },
      filtroMeioPagamento: {
        type: 'STRING',
        enum: [
          'Pix',
          'Debito',
          'Credito',
          'Dinheiro',
          'Boleto',
          'Transferencia',
          'Outro',
          'Nao informado'
        ]
      },
      filtroValor: {
        type: 'NUMBER'
      },
      filtroData: {
        type: 'STRING'
      },
      filtroDataInicio: {
        type: 'STRING'
      },
      filtroDataFim: {
        type: 'STRING'
      },
      novoDescricao: {
        type: 'STRING'
      },
      novaCategoria: {
        type: 'STRING'
      },
      novoValor: {
        type: 'NUMBER'
      },
      novaConta: {
        type: 'STRING'
      },
      novoMeioPagamento: {
        type: 'STRING',
        enum: [
          'Pix',
          'Debito',
          'Credito',
          'Dinheiro',
          'Boleto',
          'Transferencia',
          'Outro',
          'Nao informado'
        ]
      },
      novaObservacao: {
        type: 'STRING'
      },
      data: { type: 'STRING' },
      tipo: {
        type: 'STRING',
        enum: ['Receita', 'Despesa', 'Transferencia']
      },
      favorecido: { type: 'STRING' },
      novoFavorecido: { type: 'STRING' },
      descricao: { type: 'STRING' },
      categoria: { type: 'STRING' },
      valor: { type: 'NUMBER' },
      conta: { type: 'STRING' },
      meioPagamento: {
        type: 'STRING',
        enum: [
          'Pix',
          'Debito',
          'Credito',
          'Dinheiro',
          'Boleto',
          'Transferencia',
          'Outro',
          'Nao informado'
        ]
      },
      cartao: { type: 'STRING' },
      parcelas: { type: 'INTEGER' },
      observacao: { type: 'STRING' },
      precisaRevisao: { type: 'BOOLEAN' },
      motivoRevisao: { type: 'STRING' }
    },
    required: [
      'operacao',
      'precisaRevisao',
      'motivoRevisao'
    ]
  };

  const roteamentoV122 =
    rotearOperacaoFinanceiraV122_(
      texto
    );

  let operacaoRoteadaV122 =
    (
      roteamentoV122 &&
      roteamentoV122.operacao
    ) ||
    '';

  if (
    pagamentoFaturaMutacaoForcadaV122
  ) {
    operacaoRoteadaV122 =
      'PagamentoFatura';
  }

  if (
    !operacaoRoteadaV122
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'Nao consegui determinar com seguranca qual operacao financeira voce deseja executar. Reformule o pedido em uma frase curta.',
      detalhe:
        (
          roteamentoV122 &&
          roteamentoV122.motivo
        ) ||
        ''
    };
  }

  const schemaFocadoV122 =
    construirSchemaFocadoV122_(
      schema,
      operacaoRoteadaV122
    );

  const systemInstructionV124 =
    montarSystemInstructionFocadoV124_(
      operacaoRoteadaV122,
      context,
      today,
      currentTime
    );

  const payload = {
    systemInstruction: {
      parts: [
        {
          text:
            systemInstructionV124
        }
      ]
    },
    contents: [
      {
        parts: [
          {
            text:
              'Interprete esta solicitacao:\n<<<' +
              texto +
              '>>>'
          }
        ]
      }
    ],
    generationConfig: {
      temperature:
        0.1,
      maxOutputTokens:
        1200,
      responseMimeType:
        'application/json',
      responseSchema:
        schemaFocadoV122
    }
  };

  const structuredV124 =
    chamarGeminiEstruturadoV124_(
      payload,
      operacaoRoteadaV122,
      schemaFocadoV122
    );

  if (!structuredV124.ok) {
    return {
      ok: false,
      codigo:
        structuredV124.codigo ||
        'GEMINI_STRUCTURED_ERROR',
      mensagem:
        structuredV124.mensagem ||
        'Nao foi possivel interpretar a solicitacao.',
      detalhe:
        structuredV124.detalhe ||
        '',
      diagnosticoIA:
        structuredV124.diagnostico ||
        null
    };
  }

  let tx =
    structuredV124.valor;

  if (
    pagamentoFaturaMutacaoForcadaV122
  ) {
    tx =
      Object.assign(
        {},
        tx || {},
        {
          operacao:
            'PagamentoFatura'
        }
      );
  }

  tx =
    normalizarCamposAssinaturaV121_(
      tx,
      texto
    );

  const validation = validarTransacao_(tx);

  if (!validation.ok) {
    return {
      ok: false,
      mensagem: validation.mensagem,
      transacao: tx
    };
  }

  if (tx.precisaRevisao) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        tx.motivoRevisao ||
        'A solicitacao precisa de revisao.',
      transacao: tx
    };
  }

  // ------------------------------------------
  // EDICAO DE TRANSACAO - v1.2
  // ------------------------------------------

  if (tx.operacao === 'EditarTransacao') {
    return prepararEdicaoTransacao_(
      tx,
      texto,
      context,
      contextoOperacao
    );
  }

  if (tx.operacao === 'ExcluirTransacao') {
    return prepararExclusaoTransacao_(
      tx,
      texto,
      contextoOperacao
    );
  }

  if (tx.operacao === 'DesfazerOperacao') {
    return prepararDesfazerOperacao_(
      texto,
      contextoOperacao
    );
  }

  // ------------------------------------------
  // CAMADA CONVERSACIONAL / RELATORIOS
  // ------------------------------------------

  if (tx.operacao === 'ConsultaInsights') {
    return processarConsultaInsights_(
      tx,
      texto
    );
  }

  if (tx.operacao === 'ConsultaFaturas') {
    return processarConsultaFaturasRC3F1_(
      tx,
      texto
    );
  }

  if (tx.operacao === 'ConsultaAvancada') {
    return processarConsultaAvancadaV53_(
      tx,
      texto
    );
  }

  if (tx.operacao === 'ConsultaLivre') {
    return processarConsultaLivre_(
      tx,
      texto
    );
  }

  if (tx.operacao === 'GerarRelatorio') {
    return processarGeracaoRelatorio_(
      tx,
      texto
    );
  }

  // ------------------------------------------
  // ANALISE FINANCEIRA
  // ------------------------------------------

  if (tx.operacao === 'ConsultaFinanceira') {
    return processarConsultaFinanceira_(
      tx
    );
  }

  // ------------------------------------------
  // METAS FINANCEIRAS
  // ------------------------------------------

  if (tx.operacao === 'CriarMeta') {
    return processarCriacaoMeta_(
      tx,
      texto
    );
  }

  if (tx.operacao === 'AportarMeta') {
    return processarAporteMeta_(
      tx,
      texto
    );
  }

  if (tx.operacao === 'ConsultaMetas') {
    return processarConsultaMetas_(
      tx
    );
  }

  if (tx.operacao === 'StatusMeta') {
    return processarStatusMeta_(
      tx
    );
  }

  // ------------------------------------------
  // CRIAR ASSINATURA
  // ------------------------------------------

  if (tx.operacao === 'CriarAssinatura') {
    return processarCriacaoAssinatura_(
      tx,
      texto
    );
  }

  // ------------------------------------------
  // CONSULTAS DE ASSINATURA
  // ------------------------------------------

  if (tx.operacao === 'ConsultaAssinaturas') {
    return processarConsultaAssinaturas_(
      tx
    );
  }

  // ------------------------------------------
  // ALTERACAO DE ASSINATURA
  // ------------------------------------------

  if (tx.operacao === 'AlterarAssinatura') {
    return prepararAlteracaoAssinatura_(
      tx
    );
  }

  // ------------------------------------------
  // PAUSAR / CANCELAR / REATIVAR
  // ------------------------------------------

  if (tx.operacao === 'StatusAssinatura') {
    return prepararStatusAssinatura_(
      tx
    );
  }

  // ------------------------------------------
  // REGRA DETERMINISTICA DE CATEGORIA
  // ------------------------------------------

  if (
    tx.operacao === 'Movimentacao' ||
    tx.operacao === 'Recorrencia'
  ) {
    const politicaCategoria =
      aplicarPoliticaCategoriaRC3F36_(
        tx,
        texto,
        context
      );

    if (!politicaCategoria.ok) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem: politicaCategoria.mensagem,
        transacao: tx
      };
    }

    tx =
      politicaCategoria.transacao;
  }

  // ------------------------------------------
  // RECORRENCIA
  // ------------------------------------------

  if (tx.operacao === 'Recorrencia') {
    return processarCadastroRecorrencia_(
      tx,
      texto,
      context
    );
  }

  // ------------------------------------------
  // TRANSFERENCIA ENTRE CONTAS
  // ------------------------------------------

  if (tx.operacao === 'TransferenciaConta') {
    return processarTransferenciaConta_(
      tx,
      texto,
      context
    );
  }

  // ------------------------------------------
  // PAGAMENTO DE FATURA
  // ------------------------------------------

  if (tx.operacao === 'PagamentoFatura') {
    return processarPagamentoFatura_(
      tx,
      texto,
      context
    );
  }

  // ------------------------------------------
  // PIX NORMAL
  // ------------------------------------------

  const contaNaoInformada =
    !tx.conta ||
    [
      'nao informado',
      'não informado',
      ''
    ].includes(normalizarTexto_(tx.conta));

  if (
    tx.meioPagamento === 'Pix' &&
    contaNaoInformada
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Qual conta foi usada para o Pix?',
      transacao: tx
    };
  }

  // ------------------------------------------
  // REGRA DETERMINISTICA DE CARTAO
  // ------------------------------------------

  const regraCartao =
    aplicarRegraCartao_(
      tx,
      context
    );

  if (!regraCartao.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: regraCartao.mensagem,
      transacao: tx
    };
  }

  tx = regraCartao.transacao;

  const sheet =
    getFinanceSpreadsheet_()
      .getSheetByName(
        FINANCE_AI.SHEETS.TRANSACTIONS
      );

  if (!sheet) {
    return {
      ok: false,
      mensagem: 'A aba Transacoes nao existe. Execute Configurar planilha.'
    };
  }

  if (tx.meioPagamento === 'Credito') {
    return registrarCompraCredito_(
      sheet,
      tx,
      texto,
      regraCartao.cartaoSelecionado
    );
  }

  const row = [
    Utilities.getUuid(),
    parseIsoDate_(tx.data),
    safeText_(tx.tipo),
    safeText_(tx.descricao),
    safeText_(tx.categoria),
    Number(tx.valor),
    safeText_(tx.conta || 'Nao informado'),
    safeText_(tx.meioPagamento || 'Nao informado'),
    safeText_(tx.cartao || ''),
    Math.max(1, Number(tx.parcelas || 1)),
    safeText_(tx.observacao || ''),
    safeText_(texto),
    new Date(),
    '',
    '',
    '',
    safeText_(tx.favorecido || '')
  ];

  sheet.appendRow(row);
  formatarLinhaTransacao_(sheet, sheet.getLastRow());

  atualizarResumoFinanceiro_();

  return {
    ok: true,
    mensagem: montarConfirmacao_(tx),
    transacao: tx,
    linha: sheet.getLastRow()
  };
}

function processarCadastroRecorrencia_(tx, textoOriginal, context) {
  if (
    tx.frequenciaRecorrencia !== 'Mensal'
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Nesta versao, apenas recorrencias mensais estao habilitadas.',
      transacao: tx
    };
  }

  const dia =
    Number(tx.diaRecorrencia);

  if (
    !Number.isInteger(dia) ||
    dia < 1 ||
    dia > 31
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Informe um dia do mes entre 1 e 31 para a recorrencia.',
      transacao: tx
    };
  }

  const inicio =
    parseDataOpcional_(
      tx.dataInicioRecorrencia
    ) ||
    parseIsoDate_(
      tx.data
    );

  const fim =
    parseDataOpcional_(
      tx.dataFimRecorrencia
    );

  if (
    fim &&
    fim.getTime() < inicio.getTime()
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'A data final da recorrencia nao pode ser anterior ao inicio.',
      transacao: tx
    };
  }

  const contaNaoInformada =
    !tx.conta ||
    [
      'nao informado',
      'não informado',
      ''
    ].includes(normalizarTexto_(tx.conta));

  if (
    tx.meioPagamento === 'Pix' &&
    contaNaoInformada
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Qual conta deve ser usada para esta recorrencia via Pix?',
      transacao: tx
    };
  }

  let cartaoSelecionado = null;

  if (tx.meioPagamento === 'Credito') {
    const regraCartao =
      aplicarRegraCartao_(
        tx,
        context
      );

    if (!regraCartao.ok) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem: regraCartao.mensagem,
        transacao: tx
      };
    }

    tx =
      regraCartao.transacao;

    cartaoSelecionado =
      regraCartao.cartaoSelecionado;
  }

  if (
    tx.meioPagamento !== 'Credito' &&
    contaNaoInformada
  ) {
    const regraConta =
      resolverConta_(
        tx.conta,
        context.accounts || []
      );

    if (!regraConta.ok) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem: regraConta.mensagem,
        transacao: tx
      };
    }

    tx.conta =
      regraConta.conta;
  }

  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.RECURRENCES
    );

  configurarRecorrencias_(sheet);

  const row = [
    Utilities.getUuid(),
    safeText_(tx.descricao),
    safeText_(tx.tipo),
    safeText_(tx.categoria),
    Number(tx.valor),
    safeText_(tx.conta || 'Nao informado'),
    safeText_(tx.meioPagamento || 'Nao informado'),
    safeText_(tx.cartao || ''),
    dia,
    inicio,
    fim || '',
    'Sim',
    '',
    safeText_(textoOriginal),
    new Date()
  ];

  sheet.appendRow(row);

  const rowIndex =
    sheet.getLastRow();

  sheet
    .getRange(rowIndex, 5)
    .setNumberFormat('R$ #,##0.00');

  sheet
    .getRange(rowIndex, 10)
    .setNumberFormat('dd/MM/yyyy');

  sheet
    .getRange(rowIndex, 11)
    .setNumberFormat('dd/MM/yyyy');

  sheet
    .getRange(rowIndex, 13)
    .setNumberFormat('dd/MM/yyyy');

  sheet
    .getRange(rowIndex, 15)
    .setNumberFormat('dd/MM/yyyy HH:mm');

  return {
    ok: true,
    mensagem:
      'Recorrencia mensal cadastrada · ' +
      tx.descricao +
      ' · R$ ' +
      Number(tx.valor)
        .toFixed(2)
        .replace('.', ',') +
      ' · todo dia ' +
      dia,
    recorrencia: tx,
    linhaRecorrencia: rowIndex
  };
}

function processarRecorrencias() {
  const resultado =
    processarRecorrencias_();

  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    'Recorrencias processadas. Lancamentos gerados: ' +
      resultado.gerados +
      '.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function processarRecorrencias_() {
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
    return {
      gerados: 0
    };
  }

  const context =
    getFinanceContext_();

  const txSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.TRANSACTIONS
    );

  const rows =
    recSheet
      .getRange(
        2,
        1,
        recSheet.getLastRow() - 1,
        15
      )
      .getValues();

  const hoje =
    new Date();

  const hojeLocal =
    new Date(
      hoje.getFullYear(),
      hoje.getMonth(),
      hoje.getDate(),
      12,
      0,
      0
    );

  let gerados = 0;

  rows.forEach((row, index) => {
    const sheetRow =
      index + 2;

    const ativa =
      normalizarTexto_(row[11]);

    if (ativa === 'nao') {
      return;
    }

    const descricao =
      String(row[1] || '');

    const tipo =
      String(row[2] || '');

    const categoria =
      String(row[3] || '');

    const valor =
      Number(row[4] || 0);

    const conta =
      String(row[5] || '');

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

    const textoOriginal =
      String(row[13] || '');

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
      calcularPrimeiraOcorrenciaMensal_(
        inicio,
        dia
      );

    if (ultimaGeracao) {
      proxima =
        calcularProximaOcorrenciaMensal_(
          ultimaGeracao,
          dia
        );
    }

    let ultimaGeradaNestaExecucao = null;

    while (
      proxima.getTime() <=
      hojeLocal.getTime()
    ) {
      if (
        fim &&
        proxima.getTime() >
        fim.getTime()
      ) {
        break;
      }

      const tx = {
        operacao: 'Movimentacao',
        data:
          Utilities.formatDate(
            proxima,
            FINANCE_AI.TIMEZONE,
            'yyyy-MM-dd'
          ),
        tipo: tipo,
        descricao: descricao,
        categoria: categoria,
        valor: valor,
        conta: conta,
        meioPagamento: meio,
        cartao: cartao,
        parcelas: 1,
        observacao:
          'Gerado automaticamente por recorrencia mensal',
        precisaRevisao: false,
        motivoRevisao: ''
      };

      let ok = true;

      if (meio === 'Credito') {
        const regraCartao =
          aplicarRegraCartao_(
            tx,
            context
          );

        if (!regraCartao.ok) {
          ok = false;
        } else {
          const result =
            registrarCompraCredito_(
              txSheet,
              regraCartao.transacao,
              textoOriginal ||
                ('Recorrencia: ' + descricao),
              regraCartao.cartaoSelecionado
            );

          ok =
            !!result.ok;
        }
      } else {
        const rowTx = [
          Utilities.getUuid(),
          proxima,
          safeText_(tipo),
          safeText_(descricao),
          safeText_(categoria),
          valor,
          safeText_(conta || 'Nao informado'),
          safeText_(meio || 'Nao informado'),
          safeText_(cartao || ''),
          1,
          safeText_(
            'Gerado automaticamente por recorrencia mensal'
          ),
          safeText_(
            textoOriginal ||
            ('Recorrencia: ' + descricao)
          ),
          new Date(),
          '',
          '',
          ''
        ];

        txSheet.appendRow(rowTx);

        formatarLinhaTransacao_(
          txSheet,
          txSheet.getLastRow()
        );
      }

      if (!ok) {
        break;
      }

      gerados += 1;
      ultimaGeradaNestaExecucao =
        proxima;

      proxima =
        calcularProximaOcorrenciaMensal_(
          proxima,
          dia
        );
    }

    if (ultimaGeradaNestaExecucao) {
      recSheet
        .getRange(
          sheetRow,
          13
        )
        .setValue(
          ultimaGeradaNestaExecucao
        )
        .setNumberFormat(
          'dd/MM/yyyy'
        );
    }
  });

  atualizarResumoFinanceiro_();

  return {
    gerados: gerados
  };
}

function calcularPrimeiraOcorrenciaMensal_(inicio, dia) {
  // "Inicio" representa uma data de calendario, nao um horario.
  // Sem esta normalizacao, uma recorrencia criada hoje as 23h
  // com cobranca para hoje poderia ser empurrada para o mes seguinte
  // porque a ocorrencia e criada internamente ao meio-dia.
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

  let candidata =
    dataComDiaSeguro_(
      inicioLocal.getFullYear(),
      inicioLocal.getMonth(),
      dia
    );

  if (
    candidata.getTime() <
    inicioLocal.getTime()
  ) {
    candidata =
      dataComDiaSeguro_(
        inicioLocal.getFullYear(),
        inicioLocal.getMonth() + 1,
        dia
      );
  }

  return candidata;
}

function calcularProximaOcorrenciaMensal_(dataAnterior, dia) {
  return dataComDiaSeguro_(
    dataAnterior.getFullYear(),
    dataAnterior.getMonth() + 1,
    dia
  );
}

function parseDataOpcional_(iso) {
  const texto =
    String(iso || '').trim();

  if (!texto) {
    return null;
  }

  if (
    !/^\d{4}-\d{2}-\d{2}$/.test(texto)
  ) {
    return null;
  }

  const data =
    parseIsoDate_(texto);

  if (
    isNaN(
      data.getTime()
    )
  ) {
    return null;
  }

  return data;
}

function instalarGatilhoRecorrencias() {
  const triggers =
    ScriptApp.getProjectTriggers();

  const jaExiste =
    triggers.some(trigger => {
      return (
        trigger.getHandlerFunction() ===
        'processarRecorrencias_'
      );
    });

  if (!jaExiste) {
    ScriptApp
      .newTrigger(
        'processarRecorrencias_'
      )
      .timeBased()
      .everyDays(1)
      .atHour(6)
      .create();
  }

  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    jaExiste
      ? 'O processamento diario de recorrencias ja estava ativo.'
      : 'Processamento diario de recorrencias ativado.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function removerGatilhoRecorrencias() {
  const triggers =
    ScriptApp.getProjectTriggers();

  let removidos = 0;

  triggers.forEach(trigger => {
    if (
      trigger.getHandlerFunction() ===
      'processarRecorrencias_'
    ) {
      ScriptApp.deleteTrigger(trigger);
      removidos += 1;
    }
  });

  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    removidos
      ? 'Processamento diario de recorrencias desativado.'
      : 'Nao havia gatilho diario de recorrencias ativo.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function processarTransferenciaConta_(tx, textoOriginal, context) {
  const valor =
    Number(tx.valor);

  if (
    !Number.isFinite(valor) ||
    valor <= 0
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Qual foi o valor transferido?',
      transacao: tx
    };
  }

  if ((context.accountDetails || []).length < 2) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Cadastre pelo menos duas contas ativas para registrar transferencias entre contas.',
      transacao: tx
    };
  }

  const resolucao =
    resolverContasTransferencia_(
      tx.contaOrigem,
      tx.contaDestino,
      context.accountDetails || []
    );

  if (!resolucao.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: resolucao.mensagem,
      transacao: tx
    };
  }

  const origem =
    resolucao.origem;

  const destino =
    resolucao.destino;

  if (
    normalizarTexto_(origem.nome) ===
    normalizarTexto_(destino.nome)
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'A conta de origem e a conta de destino nao podem ser a mesma.',
      transacao: tx
    };
  }

  tx.tipo = 'Transferencia';
  tx.meioPagamento = 'Transferencia';
  tx.contaOrigem = origem.nome;
  tx.contaDestino = destino.nome;

  const ss =
    getFinanceSpreadsheet_();

  const transferSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.TRANSFERS
    );

  configurarTransferencias_(transferSheet);

  const dataTransferencia =
    parseIsoDate_(tx.data);

  const row = [
    Utilities.getUuid(),
    dataTransferencia,
    safeText_(origem.nome),
    safeText_(destino.nome),
    valor,
    safeText_(tx.observacao || ''),
    safeText_(textoOriginal),
    new Date()
  ];

  transferSheet.appendRow(row);

  const rowIndex =
    transferSheet.getLastRow();

  transferSheet
    .getRange(rowIndex, 2)
    .setNumberFormat('dd/MM/yyyy');

  transferSheet
    .getRange(rowIndex, 5)
    .setNumberFormat('R$ #,##0.00');

  transferSheet
    .getRange(rowIndex, 8)
    .setNumberFormat('dd/MM/yyyy HH:mm');

  atualizarResumoFinanceiro_();

  return {
    ok: true,
    mensagem:
      'Transferencia registrada · R$ ' +
      valor
        .toFixed(2)
        .replace('.', ',') +
      ' · ' +
      origem.nome +
      ' → ' +
      destino.nome,
    transacao: tx,
    linhaTransferencia: rowIndex
  };
}

function resolverContasTransferencia_(
  origemInformada,
  destinoInformado,
  accountDetails
) {
  const origemRef =
    normalizarTexto_(origemInformada);

  const destinoRef =
    normalizarTexto_(destinoInformado);

  const origemVazia =
    !origemRef ||
    origemRef === 'nao informado';

  const destinoVazia =
    !destinoRef ||
    destinoRef === 'nao informado';

  // Nenhuma conta informada: não há base determinística suficiente.
  if (
    origemVazia &&
    destinoVazia
  ) {
    return {
      ok: false,
      mensagem:
        'Informe a conta de origem e a conta de destino da transferencia.'
    };
  }

  let origem = null;
  let destino = null;

  if (!origemVazia) {
    const resultadoOrigem =
      localizarContaDetalhada_(
        origemInformada,
        accountDetails
      );

    if (!resultadoOrigem.ok) {
      return {
        ok: false,
        mensagem:
          'Conta de origem: ' +
          resultadoOrigem.mensagem
      };
    }

    origem =
      resultadoOrigem.conta;
  }

  if (!destinoVazia) {
    const resultadoDestino =
      localizarContaDetalhada_(
        destinoInformado,
        accountDetails
      );

    if (!resultadoDestino.ok) {
      return {
        ok: false,
        mensagem:
          'Conta de destino: ' +
          resultadoDestino.mensagem
      };
    }

    destino =
      resultadoDestino.conta;
  }

  // Se houver exatamente duas contas, podemos inferir o lado ausente.
  if (
    accountDetails.length === 2 &&
    origem &&
    !destino
  ) {
    destino =
      accountDetails.find(account => {
        return (
          normalizarTexto_(account.nome) !==
          normalizarTexto_(origem.nome)
        );
      });
  }

  if (
    accountDetails.length === 2 &&
    destino &&
    !origem
  ) {
    origem =
      accountDetails.find(account => {
        return (
          normalizarTexto_(account.nome) !==
          normalizarTexto_(destino.nome)
        );
      });
  }

  if (!origem) {
    return {
      ok: false,
      mensagem:
        'Qual foi a conta de origem? Contas ativas: ' +
        accountDetails
          .map(account => account.nome)
          .join(', ')
    };
  }

  if (!destino) {
    return {
      ok: false,
      mensagem:
        'Qual foi a conta de destino? Contas ativas: ' +
        accountDetails
          .map(account => account.nome)
          .join(', ')
    };
  }

  return {
    ok: true,
    origem: origem,
    destino: destino
  };
}

function localizarContaDetalhada_(referencia, accountDetails) {
  const ref =
    normalizarTexto_(referencia);

  if (!ref) {
    return {
      ok: false,
      mensagem: 'conta nao informada.'
    };
  }

  const porNome =
    accountDetails.filter(account => {
      return (
        normalizarTexto_(account.nome) === ref
      );
    });

  if (porNome.length === 1) {
    return {
      ok: true,
      conta: porNome[0]
    };
  }

  const porInstituicao =
    accountDetails.filter(account => {
      return (
        normalizarTexto_(account.instituicao) === ref
      );
    });

  if (porInstituicao.length === 1) {
    return {
      ok: true,
      conta: porInstituicao[0]
    };
  }

  if (
    porNome.length > 1 ||
    porInstituicao.length > 1
  ) {
    return {
      ok: false,
      mensagem:
        'referencia ambigua. Use o nome exato da conta cadastrada.'
    };
  }

  return {
    ok: false,
    mensagem:
      'a conta "' +
      referencia +
      '" nao esta cadastrada.'
  };
}

function processarPagamentoFatura_(tx, textoOriginal, context) {
  const valor =
    Number(tx.valor);

  if (
    !Number.isFinite(valor) ||
    valor <= 0
  ) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Qual foi o valor pago da fatura?',
      transacao: tx
    };
  }

  const dataPagamento =
    parseIsoDate_(tx.data);

  const regraCartao =
    resolverCartao_(
      tx.cartao,
      context.cards || []
    );

  if (!regraCartao.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: regraCartao.mensagem,
      transacao: tx
    };
  }

  const card =
    regraCartao.cartao;

  tx.cartao =
    card.nome;

  const regraConta =
    resolverConta_(
      tx.conta,
      context.accounts || []
    );

  if (!regraConta.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: regraConta.mensagem,
      transacao: tx
    };
  }

  tx.conta =
    regraConta.conta;

  const faturas =
    calcularFaturas_();

  const regraCompetencia =
    resolverCompetenciaFatura_(
      card.nome,
      tx.competenciaFatura,
      dataPagamento,
      valor,
      faturas
    );

  if (!regraCompetencia.ok) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: regraCompetencia.mensagem,
      transacao: tx
    };
  }

  const competencia =
    regraCompetencia.competencia;

  const invoice =
    regraCompetencia.fatura;

  const ss =
    getFinanceSpreadsheet_();

  const paymentSheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.CARD_PAYMENTS
    );

  configurarPagamentosFatura_(paymentSheet);

  const row = [
    Utilities.getUuid(),
    dataPagamento,
    safeText_(card.nome),
    safeText_(tx.conta),
    competencia,
    valor,
    safeText_(textoOriginal),
    new Date()
  ];

  paymentSheet.appendRow(row);

  const rowIndex =
    paymentSheet.getLastRow();

  paymentSheet
    .getRange(rowIndex, 2)
    .setNumberFormat('dd/MM/yyyy');

  paymentSheet
    .getRange(rowIndex, 6)
    .setNumberFormat('R$ #,##0.00');

  paymentSheet
    .getRange(rowIndex, 8)
    .setNumberFormat('dd/MM/yyyy HH:mm');

  atualizarResumoFinanceiro_();

  const saldoAnterior =
    Number(invoice.saldo || 0);

  const saldoDepois =
    Math.max(
      0,
      Math.round(
        (saldoAnterior - valor) * 100
      ) / 100
    );

  const status =
    saldoDepois <= 0.005
      ? 'Paga'
      : 'Parcial';

  return {
    ok: true,
    mensagem:
      'Pagamento de fatura registrado · Cartao: ' +
      card.nome +
      ' · Competencia: ' +
      competencia +
      ' · R$ ' +
      valor
        .toFixed(2)
        .replace('.', ',') +
      ' · Conta: ' +
      tx.conta +
      ' · Status: ' +
      status,
    transacao: tx,
    competenciaFatura: competencia,
    linhaPagamento: rowIndex
  };
}

function resolverCartao_(cartaoInformado, cards) {
  if (!cards.length) {
    return {
      ok: false,
      mensagem: 'Nenhum cartao ativo esta cadastrado.'
    };
  }

  const informado =
    normalizarTexto_(cartaoInformado);

  const vazio =
    !informado ||
    informado === 'nao informado';

  if (vazio) {
    if (cards.length === 1) {
      return {
        ok: true,
        cartao: cards[0]
      };
    }

    return {
      ok: false,
      mensagem:
        'Qual cartao teve a fatura paga? Cartoes ativos: ' +
        cards
          .map(card => card.nome)
          .join(', ')
    };
  }

  const encontrados =
    cards.filter(card => {
      const nome =
        normalizarTexto_(card.nome);

      const instituicao =
        normalizarTexto_(card.instituicao);

      return (
        nome === informado ||
        instituicao === informado
      );
    });

  if (encontrados.length === 1) {
    return {
      ok: true,
      cartao: encontrados[0]
    };
  }

  return {
    ok: false,
    mensagem:
      'O cartao "' +
      cartaoInformado +
      '" nao esta cadastrado ou e ambiguo.'
  };
}

function resolverConta_(contaInformada, accounts) {
  if (!accounts.length) {
    return {
      ok: false,
      mensagem: 'Nenhuma conta ativa esta cadastrada.'
    };
  }

  const informado =
    normalizarTexto_(contaInformada);

  const vazio =
    !informado ||
    informado === 'nao informado';

  if (vazio) {
    if (accounts.length === 1) {
      return {
        ok: true,
        conta: accounts[0]
      };
    }

    return {
      ok: false,
      mensagem:
        'Qual conta foi usada para pagar a fatura? Contas ativas: ' +
        accounts.join(', ')
    };
  }

  const encontrados =
    accounts.filter(account => {
      return (
        normalizarTexto_(account) === informado
      );
    });

  if (encontrados.length === 1) {
    return {
      ok: true,
      conta: encontrados[0]
    };
  }

  return {
    ok: false,
    mensagem:
      'A conta "' +
      contaInformada +
      '" nao esta cadastrada.'
  };
}

function resolverCompetenciaFatura_(
  cardName,
  competenciaInformada,
  dataPagamento,
  valorPagamento,
  faturas
) {
  const cardNorm =
    normalizarTexto_(cardName);

  const candidatas =
    faturas.filter(item => {
      return (
        normalizarTexto_(item.cartao) === cardNorm &&
        item.saldo > 0.005
      );
    });

  if (!candidatas.length) {
    return {
      ok: false,
      mensagem:
        'Nao existe fatura em aberto para o cartao ' +
        cardName +
        '.'
    };
  }

  const competencia =
    String(
      competenciaInformada || ''
    ).trim();

  if (competencia) {
    if (!/^\d{4}-\d{2}$/.test(competencia)) {
      return {
        ok: false,
        mensagem:
          'A competencia da fatura deve estar no formato AAAA-MM.'
      };
    }

    const encontrada =
      candidatas.find(item => {
        return item.competencia === competencia;
      });

    if (!encontrada) {
      return {
        ok: false,
        mensagem:
          'Nao encontrei uma fatura em aberto de ' +
          cardName +
          ' para ' +
          competencia +
          '.'
      };
    }

    return {
      ok: true,
      competencia: encontrada.competencia,
      fatura: encontrada
    };
  }

  // 1) Se o valor bate exatamente com uma única fatura em aberto, usa ela.
  const porValor =
    candidatas.filter(item => {
      return (
        Math.abs(
          Number(item.saldo) -
          Number(valorPagamento)
        ) <= 0.01
      );
    });

  if (porValor.length === 1) {
    return {
      ok: true,
      competencia: porValor[0].competencia,
      fatura: porValor[0]
    };
  }

  // 2) Caso contrário, escolhe deterministicamente a fatura em aberto
  // com vencimento mais próximo da data do pagamento.
  const ordenadas =
    candidatas
      .map(item => {
        return {
          item: item,
          distancia:
            Math.abs(
              item.vencimento.getTime() -
              dataPagamento.getTime()
            )
        };
      })
      .sort((a, b) => {
        return (
          a.distancia - b.distancia
        );
      });

  const melhor =
    ordenadas[0];

  const diasDistancia =
    melhor.distancia /
    (1000 * 60 * 60 * 24);

  // Fora de uma janela razoável, é mais seguro pedir a competência.
  if (diasDistancia > 60) {
    return {
      ok: false,
      mensagem:
        'Qual fatura foi paga? Informe a competencia, por exemplo: "fatura de setembro de 2026".'
    };
  }

  return {
    ok: true,
    competencia: melhor.item.competencia,
    fatura: melhor.item
  };
}

function aplicarRegraCartao_(tx, context) {
  if (tx.meioPagamento !== 'Credito') {
    return {
      ok: true,
      transacao: tx,
      cartaoSelecionado: null
    };
  }

  // Compra no crédito é sempre uma despesa.
  tx.tipo = 'Despesa';

  const cards = context.cards || [];

  if (cards.length === 0) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'Nenhum cartao ativo esta cadastrado.'
    };
  }

  const cartaoInformado =
    tx.cartao &&
    ![
      '',
      'nao informado',
      'não informado'
    ].includes(normalizarTexto_(tx.cartao));

  if (cartaoInformado) {
    const informado = normalizarTexto_(tx.cartao);

    const encontrados =
      cards.filter(card => {
        const nome = normalizarTexto_(card.nome);
        const instituicao = normalizarTexto_(card.instituicao);

        return (
          nome === informado ||
          instituicao === informado
        );
      });

    if (encontrados.length === 1) {
      const card = encontrados[0];

      tx.cartao = card.nome;

      if (card.contaVinculada) {
        tx.conta = card.contaVinculada;
      }

      return {
        ok: true,
        transacao: tx,
        cartaoSelecionado: card
      };
    }

    return {
      ok: false,
      precisaRevisao: true,
      mensagem:
        'O cartao "' +
        tx.cartao +
        '" nao esta cadastrado.'
    };
  }

  if (cards.length === 1) {
    const card = cards[0];

    tx.cartao = card.nome;

    if (card.contaVinculada) {
      tx.conta = card.contaVinculada;
    }

    return {
      ok: true,
      transacao: tx,
      cartaoSelecionado: card
    };
  }

  return {
    ok: false,
    precisaRevisao: true,
    mensagem:
      'Qual cartao foi usado? Cartoes ativos: ' +
      cards.map(card => card.nome).join(', ')
  };
}

