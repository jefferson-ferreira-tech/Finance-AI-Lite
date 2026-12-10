function instalarMelhoriasV126() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getFinanceSpreadsheet_();
    const tx = ss.getSheetByName(FINANCE_AI.SHEETS.TRANSACTIONS);
    if (!tx) throw new Error('A aba Transacoes nao existe.');
    const esperados = ['ID', 'Data', 'Tipo', 'Descricao', 'Categoria', 'Valor', 'Conta', 'Meio de pagamento', 'Cartao', 'Parcelas', 'Observacao', 'Texto original', 'Registrado em', 'Parcela atual', 'Grupo parcelamento', 'Data da compra'];
    const atuais = tx.getRange(1, 1, 1, 16).getValues()[0];
    if (esperados.some((h, i) => normalizarTexto_(h) !== normalizarTexto_(atuais[i]))) {
      throw new Error('O cabecalho de Transacoes difere da v1.2.5. Confira a estrutura antes de instalar.');
    }
    if (tx.getMaxColumns() < 17) tx.insertColumnsAfter(tx.getMaxColumns(), 17 - tx.getMaxColumns());
    const extra = String(tx.getRange(1, 17).getValue() || '').trim();
    if (extra && normalizarTexto_(extra) !== 'favorecido') throw new Error('A coluna Q ja esta ocupada: ' + extra);
    tx.getRange(1, 17).setValue('Favorecido');
    formatHeader_(tx.getRange(1, 17));
    tx.setColumnWidth(17, 200);

    const categorias = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CATEGORIES);
    configurarCategorias_(categorias);
    const catRows = categorias.getDataRange().getValues();
    const musica = catRows.slice(1).find(r => normalizarTexto_(r[0]) === 'despesa' && normalizarTexto_(r[1]) === 'musica');
    if (musica && normalizarTexto_(musica[2]) === 'nao') throw new Error('A categoria Música existe, mas esta inativa. Ative-a para continuar.');
    if (!musica) categorias.appendRow(['Despesa', 'Música', 'Sim', 'gravadora, subliminal senses, distribuidora musical, distribuicao musical, masterizacao']);
    const nomeMusica = musica ? String(musica[1]) : 'Música';

    const regras = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CATEGORY_RULES);
    configurarRegrasCategorias_(regras);
    const existentes = regras.getDataRange().getValues().slice(1);
    const avisos = [];
    ['gravadora', 'subliminal senses', 'distribuidora musical', 'distribuicao musical', 'masterizacao'].forEach(termo => {
      // Uma regra personalizada existente, inclusive inativa, tem sua identidade preservada.
      const anterior = existentes.find(r => normalizarTexto_(r[1]) === termo);
      if (!anterior) regras.appendRow([90, termo, nomeMusica, 'Sim']);
      else if (normalizarTexto_(anterior[2]) !== 'musica' || normalizarTexto_(anterior[3]) === 'nao') avisos.push('Regra existente preservada: ' + termo);
    });
    SpreadsheetApp.flush();
    const resultado = {ok: true, versao: FINANCE_AI.VERSION, mensagem: 'Favorecido e categoria Música instalados. Nenhum lancamento foi criado ou alterado.', avisos: avisos};
    console.log(JSON.stringify(resultado));
    return resultado;
  } finally {
    lock.releaseLock();
  }
}

function pagamentoAvulsoV126_(texto) {
  const t = normalizarTexto_(texto);
  // Não intercepta consultas, correções ou fluxos que precisam de outro modelo financeiro.
  if (/^(?:quanto|qual|quais|como|onde|quando|mostre|liste|compare|resuma|analise)\b/.test(t)) return false;
  if (/\b(?:editar|edite|altere|alterar|corrigir|corrija|excluir|exclua|delete|desfazer|recorrente|recorrencia|mensalmente|emprestimo|emprestei|estorno|reembolso|recebi|ganhei|fatura|assinatura)\b|\b(?:todo\s+mes|vou\s+(?:pagar|transferir)|irei\s+(?:pagar|transferir))\b/.test(t)) return false;
  return /\b(?:mandei|enviei|transferi|paguei|gastei)\b|\bfiz\s+(?:um\s+)?pix\b/.test(t);
}

function extrairDestinatarioV126_(texto) {
  const raw = String(texto || '').trim();
  const match = raw.match(/\b(?:para|pra|pro)\s+(.+?)(?=\s+(?:(?:pelo|pela|via|por)\s+(?:pix|ted|transfer[eê]ncia|boleto)|(?:da|do|de|pela|pelo|na|no)\s+(?:minha\s+)?conta\b|(?:da|do)\s+(?:santander|nubank|ita[uú]|bradesco|caixa|inter)\b|hoje\b|ontem\b|anteontem\b|em\s+\d{1,2}\/|categoria\b|referente\b|referentes\b)|[,;\n]|$)/i);
  if (!match) return '';
  return match[1].trim().replace(/^(?:a|o|à|ao)\s+/i, '').replace(/[.!?]+$/, '').trim().slice(0, 200);
}

function analisarDestinoV126_(texto, context) {
  const nome = extrairDestinatarioV126_(texto);
  if (!nome) return null;
  const key = normalizarTexto_(nome).replace(/^(?:(?:a|o)\s+)?(?:minha\s+|meu\s+)?(?:conta\s+(?:do\s+|da\s+|no\s+|na\s+)?)?/, '').trim();
  const contas = (context && context.accountDetails) || [];
  const matches = contas.filter(c => key === normalizarTexto_(c.nome));
  if (matches.length === 1) return {tipo: 'propria', nome: matches[0].nome};
  // Uma conta sem cadastro/identidade suficiente exige esclarecimento.
  if (/\b(?:minha\s+conta|meu\s+banco|poupanca|reserva)\b/.test(normalizarTexto_(nome)) || /^(?:conta\b|banco\b|santander$|nubank$|itau$|bradesco$|caixa$|inter$)/.test(key)) {
    return {tipo: 'ambigua', nome: nome};
  }
  if (/\s+e\s+|\b(?:pessoas|varias|varios)\b/.test(normalizarTexto_(nome))) return {tipo: 'ambigua', nome: nome};
  return {tipo: 'terceiro', nome: nome.replace(/^gravadora\s+/i, '').trim()};
}

function categoriaExplicitaV126_(texto, context) {
  const match = String(texto || '').match(/\bcategoria\s*[:=\-]?\s*(.+?)(?=[,;\n]|$)/i);
  if (!match) return '';
  const key = normalizarTexto_(match[1].replace(/[.!?]+$/, ''));
  return ((context && context.categories) || []).find(c => normalizarTexto_(c) === key) || '';
}

function complementarFavorecidoV126_(tx, texto, context) {
  const out = Object.assign({}, tx || {});
  if (out.tipo !== 'Despesa' || out.operacao === 'TransferenciaConta') return out;
  const destino = analisarDestinoV126_(texto, context);
  if (destino && destino.tipo === 'terceiro') out.favorecido = destino.nome;
  else if (destino) out.favorecido = '';
  else out.favorecido = String(out.favorecido || '').trim().slice(0, 200);
  if (out.favorecido && (!out.descricao || /^(?:mandei|enviei|transferi)\b/.test(normalizarTexto_(out.descricao)))) {
    out.descricao = 'Pagamento para ' + out.favorecido;
  }
  return out;
}

function interpretarPagamentoDiretoV126_(texto, context) {
  if (!pagamentoAvulsoV126_(texto)) return null;
  const destino = analisarDestinoV126_(texto, context);
  if (!destino) return null;
  function revisar(mensagem) { return {ok: false, precisaRevisao: true, mensagem: mensagem}; }
  if (destino.tipo === 'ambigua') return revisar('O destino "' + destino.nome + '" e uma conta sua ou um terceiro? Informe o destinatario e a conta de origem.');
  const valorMatch = String(texto).match(/\b(?:mandei|enviei|transferi|paguei|gastei|fiz\s+(?:um\s+)?pix\s+(?:de\s+)?)\s*(?:r\$\s*)?(\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?|\d+(?:,\d{1,2}|\.\d{1,2})?)/i);
  const valor = valorMatch ? numeroMoedaV121C_(valorMatch[1]) : null;
  if (valor === null) return revisar('Qual foi o valor do pagamento?');
  if (/\b(?:e|mais)\s+(?:r\$\s*)?\d/.test(normalizarTexto_(texto))) return revisar('Envie um pagamento por mensagem, com um unico destinatario e valor.');
  const data = extrairDataMovimentacaoV121C_(texto);
  if (!data) return revisar('Informe uma data valida para o pagamento.');
  // Não assume a primeira conta: usa apenas uma conta explicitamente citada fora do destino.
  const trechoOrigem = String(texto).replace(/\b(?:para|pra|pro)\s+.+?(?=\s+(?:(?:pelo|pela|via|por)\s+(?:pix|ted|transfer[eê]ncia)|(?:da|do|de|pela|pelo|na|no)\s+(?:minha\s+)?conta\b|(?:da|do)\s+(?:santander|nubank|ita[uú]|bradesco|caixa|inter)\b|hoje\b|ontem\b|categoria\b)|[,;\n]|$)/i, ' ');
  const contas = (context && context.accountDetails) || [];
  const citadas = contas.filter(c => {
    const nome = normalizarTexto_(c.nome);
    const t = normalizarTexto_(trechoOrigem);
    return nome && (' ' + t.replace(/[.,;:!?]/g, ' ') + ' ').includes(' ' + nome + ' ');
  });
  if (citadas.length !== 1) return revisar('Qual conta foi usada para o pagamento? Informe uma conta cadastrada.');
  const conta = citadas[0].nome;
  if (destino.tipo === 'propria') {
    return {ok: true, context: context, tx: {operacao: 'TransferenciaConta', data: data, valor: valor, contaOrigem: conta, contaDestino: destino.nome, descricao: 'Transferencia entre contas', observacao: '', precisaRevisao: false}};
  }
  const meio = extrairMeioMovimentacaoV121C_(texto);
  if (meio === 'Credito') return null; // Cartão usa o fluxo especializado de compras.
  const catMatch = String(texto).match(/\bcategoria\b/i);
  const categoria = categoriaExplicitaV126_(texto, context);
  if (catMatch && !categoria) return revisar('A categoria informada nao esta cadastrada/ativa. Confira o nome da categoria.');
  return {ok: true, context: context, tx: {
    operacao: 'Movimentacao', tipo: 'Despesa', data: data, valor: valor,
    conta: conta, meioPagamento: /\bted\b/.test(normalizarTexto_(texto)) ? 'Outro' : meio,
    cartao: '', parcelas: 1, favorecido: destino.nome,
    descricao: descricaoPagamentoV126_(texto, destino.nome),
    categoria: categoria || categoriaPadraoMovimentacaoV121C_('Despesa', context.categories),
    observacao: /\bted\b/.test(normalizarTexto_(texto)) ? 'Pagamento via TED' : '', precisaRevisao: false, motivoRevisao: ''
  }};
}

function descricaoPagamentoV126_(texto, favorecido) {
  const motivo = String(texto || '').match(/\breferente(?:s)?\s+(?:a[oà]?\s+)?(.+?)(?=\s+(?:via|pelo|pela)\b|\s+(?:da|do)\s+conta\b|\s+categoria\b|[,;\n]|$)/i);
  return motivo ? motivo[1].trim().slice(0, 200) : 'Pagamento para ' + favorecido;
}

// Teste sem escrita na planilha ou chamadas ao Gemini. Executar pelo editor Apps Script.
function testarMelhoriasV126() {
  const context = {
    accounts: ['Santander', 'Nubank'],
    accountDetails: [{nome: 'Santander'}, {nome: 'Nubank'}],
    categories: ['Outros', 'Música', 'Moradia'],
    categoryRules: [{prioridade: 90, textoContem: 'subliminal senses', categoria: 'Música'}]
  };
  const testes = [];
  const add = (nome, ok) => testes.push({nome: nome, ok: !!ok});
  const mae = interpretarPagamentoDiretoV126_('mandei 200 reais para minha mãe pelo Pix da conta Santander', context);
  add('Mae: despesa, Pix, Santander, R$ 200', mae.ok && mae.tx.tipo === 'Despesa' && mae.tx.valor === 200 && mae.tx.conta === 'Santander' && mae.tx.meioPagamento === 'Pix');
  add('Mae: favorecido e descricao limpa', mae.ok && mae.tx.favorecido === 'minha mãe' && mae.tx.descricao === 'Pagamento para minha mãe');
  const gravadoraTexto = 'gastei 75 reais para gravadora Subliminal Senses pelo pix da conta Santander';
  const gravadora = interpretarPagamentoDiretoV126_(gravadoraTexto, context);
  const categoria = aplicarPoliticaCategoriaRC3F36_(gravadora.tx, gravadoraTexto, context, []);
  add('Gravadora: favorecido e Música', categoria.ok && categoria.transacao.favorecido === 'Subliminal Senses' && categoria.transacao.categoria === 'Música');
  const interna = interpretarPagamentoDiretoV126_('transferi 300 do Santander para o Nubank via Pix', context);
  add('Conta propria: transferencia interna', interna.ok && interna.tx.operacao === 'TransferenciaConta');
  add('Conta ausente: pede esclarecimento', interpretarPagamentoDiretoV126_('mandei 50 para minha mãe via Pix', context).precisaRevisao);
  add('Destino bancario desconhecido: pede esclarecimento', interpretarPagamentoDiretoV126_('transferi 50 do Santander para o Bradesco', context).precisaRevisao);
  add('Consultas nao sao pagamentos', interpretarPagamentoDiretoV126_('quanto transferi para minha mãe este ano?', context) === null);
  add('Recorrencias nao sao interceptadas', interpretarPagamentoDiretoV126_('mandei 50 para minha mãe todo mes', context) === null);
  const explicitoTexto = 'paguei 75 para Subliminal Senses via Pix da conta Santander, categoria Outros';
  const explicito = interpretarPagamentoDiretoV126_(explicitoTexto, context);
  add('Categoria explicita preservada', aplicarPoliticaCategoriaRC3F36_(explicito.tx, explicitoTexto, context, []).transacao.categoria === 'Outros');
  add('Favorecido no contrato de edicao', camposSchemaOperacaoV122_('EditarTransacao').includes('novoFavorecido'));
  const resultado = {ok: testes.every(t => t.ok), aprovados: testes.filter(t => t.ok).length, total: testes.length, testes: testes};
  console.log(JSON.stringify(resultado));
  return resultado;
}

function instalarMelhoriasV127() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getFinanceSpreadsheet_();
    const categorias = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CATEGORIES);
    configurarCategorias_(categorias);

    const catRows = categorias.getDataRange().getValues();
    const existentesCat = new Set(
      catRows.slice(1).map(r => normalizarTexto_(r[0]) + '::' + normalizarTexto_(r[1]))
    );

    const novasCategorias = [
      ['Receita', 'Rendimentos', 'Sim', 'rendimento, dividendo, jcp, cdb, tesouro, selic, fii, poupanca'],
      ['Receita', 'Vendas', 'Sim', 'venda, vendi, desapego, olx, mercado livre, enjoei'],
      ['Despesa', 'Mercado', 'Sim', 'mercado, supermercado, hipermercado, hortifruti, acougue, padaria, atacadao, assai, carrefour, pao de acucar'],
      ['Despesa', 'Restaurantes e delivery', 'Sim', 'restaurante, lanche, lanchonete, ifood, rappi, 99food, hamburguer, pizza, cafe, cafeteria, almoco, jantar'],
      ['Despesa', 'Vestuario e cuidados', 'Sim', 'roupa, tenis, calcado, camiseta, calca, barbearia, cabeleireiro, salao, cosmetico, perfume'],
      ['Despesa', 'Pets', 'Sim', 'pet, petshop, racao, veterinario, banho e tosa, cobasi, petz'],
      ['Despesa', 'Presentes e doacoes', 'Sim', 'presente, aniversario, doacao, mimo, floricultura'],
      ['Despesa', 'Viagens', 'Sim', 'viagem, hotel, pousada, airbnb, passagem, hospedagem, booking'],
      ['Despesa', 'Investimentos e reserva', 'Sim', 'investimento, aporte, corretora, tesouro direto, cdb, acoes, fii, cripto, reserva']
    ];

    const categoriasAdicionadas = [];
    novasCategorias.forEach(row => {
      const chave = normalizarTexto_(row[0]) + '::' + normalizarTexto_(row[1]);
      if (!existentesCat.has(chave)) {
        categorias.appendRow(row);
        existentesCat.add(chave);
        categoriasAdicionadas.push(row[1]);
      }
    });

    // Ajusta sobreposicao padrao de 'streaming' em Lazer se ainda estiver identico ao template antigo.
    const avisos = [];
    for (let i = 1; i < catRows.length; i += 1) {
      if (normalizarTexto_(catRows[i][0]) === 'despesa' && normalizarTexto_(catRows[i][1]) === 'lazer') {
        const kwAtual = normalizarTexto_(catRows[i][3]);
        if (kwAtual === 'cinema, bar, festa, streaming') {
          categorias.getRange(i + 1, 4).setValue('cinema, bar, festa, show, ingresso, teatro, parque');
        }
      }
    }

    const regras = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CATEGORY_RULES);
    configurarRegrasCategorias_(regras);
    const regraRows = regras.getDataRange().getValues().slice(1);
    const novasRegras = [
      [100, '99app', 'Transporte', 'Sim'],
      [100, '99 pop', 'Transporte', 'Sim'],
      [100, 'rappi', 'Restaurantes e delivery', 'Sim'],
      [100, 'assai', 'Mercado', 'Sim'],
      [100, 'atacadao', 'Mercado', 'Sim'],
      [100, 'netflix', 'Assinaturas', 'Sim'],
      [100, 'youtube premium', 'Assinaturas', 'Sim'],
      [95, 'petz', 'Pets', 'Sim'],
      [95, 'cobasi', 'Pets', 'Sim'],
      [95, 'airbnb', 'Viagens', 'Sim']
    ];

    const regrasAdicionadas = [];
    novasRegras.forEach(nova => {
      const termoNorm = normalizarTexto_(nova[1]);
      const jaExiste = regraRows.find(r => normalizarTexto_(r[1]) === termoNorm);
      if (!jaExiste) {
        regras.appendRow(nova);
        regrasAdicionadas.push(nova[1] + ' -> ' + nova[2]);
      } else if (normalizarTexto_(jaExiste[2]) !== normalizarTexto_(nova[2]) || normalizarTexto_(jaExiste[3]) === 'nao') {
        avisos.push('Regra existente preservada: ' + nova[1]);
      }
    });

    const budgetsSheet = ss.getSheetByName(FINANCE_AI.SHEETS.BUDGETS);
    if (budgetsSheet) {
      sincronizarCategoriasOrcamento_(budgetsSheet);
    }

    invalidarFinanceContextCache_();
    SpreadsheetApp.flush();
    const resultado = {
      ok: true,
      versao: FINANCE_AI.VERSION,
      categoriasAdicionadas: categoriasAdicionadas,
      regrasAdicionadas: regrasAdicionadas,
      avisos: avisos
    };
    console.log(JSON.stringify(resultado));
    return resultado;
  } finally {
    lock.releaseLock();
  }
}


// ===================================================================
// v1.2.7 — GESTAO E APRENDIZADO DE CATEGORIAS PELO CHAT
// ===================================================================

const FINANCE_AI_LAST_RULE_CACHE_KEY_ = 'FINANCE_AI_V127_LAST_RULE_SUGGESTION';

function extrairTermoAprendizadoV127_(tx) {
  const fav = String((tx && tx.favorecido) || '').trim();
  if (fav && normalizarTexto_(fav).length >= 3) {
    return fav;
  }
  let desc = String((tx && tx.descricao) || '').trim();
  desc = desc.replace(/^Pagamento\s+para\s+/i, '').trim();
  if (desc && normalizarTexto_(desc).length >= 3) {
    return desc;
  }
  return '';
}

function sugerirRegraAposEdicaoCategoriaV127_(antes, depois, context) {
  const catAntes = normalizarTexto_(antes && antes.categoria);
  const catDepois = String((depois && depois.categoria) || '').trim();
  if (!catDepois || catAntes === normalizarTexto_(catDepois)) {
    return '';
  }

  const termo = extrairTermoAprendizadoV127_(depois);
  if (!termo) return '';

  const termoNorm = normalizarTexto_(termo);
  const regras = (context && Array.isArray(context.categoryRules)) ? context.categoryRules : [];
  const jaTemRegra = regras.some(r => normalizarTexto_(r.textoContem) === termoNorm);
  if (jaTemRegra) return '';

  try {
    if (typeof CacheService !== 'undefined' && CacheService.getScriptCache) {
      CacheService.getScriptCache().put(
        FINANCE_AI_LAST_RULE_CACHE_KEY_,
        JSON.stringify({ termo: termo, categoria: catDepois }),
        600
      );
    }
  } catch (e) {}

  return 'Dica: quer fixar "' + termo + '" em "' + catDepois + '" para as proximas? Responda "fixar regra" ou "cria regra ' + termo + ' -> ' + catDepois + '".';
}

function interpretarComandoCategoriaChatV127_(texto) {
  const raw = String(texto || '').trim();
  const t = normalizarTexto_(raw);
  if (!t) return null;

  // Confirmacao rapida da ultima sugestao de regra pos-edicao
  if (/^(?:sim[,!]?\s*)?(?:fixar|cria|criar|salvar|salva)\s+(?:essa\s+)?regra\.?$/i.test(t)) {
    return { acao: 'ConfirmarSugestaoRegra' };
  }

  // Listar categorias
  if (/^(?:quais\s+(?:sao\s+)?(?:as\s+|minhas\s+)?categorias?|listar?\s+categorias?|minhas\s+categorias?|ver\s+categorias?)\??$/i.test(t)) {
    return { acao: 'ListarCategorias' };
  }

  // Listar regras
  if (/^(?:quais\s+(?:sao\s+)?(?:as\s+|minhas\s+)?regras?(?:\s+de\s+categorias?)?|listar?\s+regras?(?:\s+de\s+categorias?)?|ver\s+regras?)\??$/i.test(t)) {
    return { acao: 'ListarRegras' };
  }

  // Simular ou aplicar reclassificacao de Outros
  if (/^(?:simular\s+reclassificacao|prever\s+reclassificacao|quais\s+outros\s+podem\s+ser\s+reclassificados)\??$/i.test(t)) {
    return { acao: 'ReclassificarOutros', aplicar: false };
  }
  if (/^(?:reclassificar\s+outros(?:\s+agora)?|aplicar\s+reclassificacao)\.?$/i.test(t)) {
    return { acao: 'ReclassificarOutros', aplicar: true };
  }

  // Criar categoria: "criar categoria Despesa Academia" ou "nova categoria Academia"
  const matchNovaCat = raw.match(/^(?:criar|adicionar|nova)\s+categoria\s+(?:(receita|despesa|transferencia)\s+)?(.+?)$/i);
  if (matchNovaCat) {
    const tipoRaw = normalizarTexto_(matchNovaCat[1] || 'despesa');
    const tipo = tipoRaw === 'receita' ? 'Receita' : (tipoRaw === 'transferencia' ? 'Transferencia' : 'Despesa');
    const nome = matchNovaCat[2].replace(/[.!?]+$/, '').trim();
    if (nome) {
      return { acao: 'CriarCategoria', tipo: tipo, nome: nome };
    }
  }

  // Desativar categoria ou regra
  const matchDesativarCat = raw.match(/^(?:desativar|inativar)\s+categoria\s+(.+?)$/i);
  if (matchDesativarCat) {
    return { acao: 'DesativarCategoria', nome: matchDesativarCat[1].replace(/[.!?]+$/, '').trim() };
  }

  const matchDesativarRegra = raw.match(/^(?:desativar|inativar|remover)\s+regra\s+(.+?)$/i);
  if (matchDesativarRegra) {
    return { acao: 'DesativarRegra', termo: matchDesativarRegra[1].replace(/[.!?]+$/, '').trim() };
  }

  // Criar regra: "cria regra assai -> Mercado", "regra: cobasi = Pets", "sempre categorizar uber como Transporte"
  const matchRegraSeta = raw.match(/^(?:cria|criar|adiciona|adicionar|nova)?\s*regra\s*[:=]?\s*(.+?)\s*(?:->|=>|=|\bpara\b|\bcomo\b)\s*(.+?)$/i);
  if (matchRegraSeta) {
    const termo = matchRegraSeta[1].replace(/^["']|["']$/g, '').trim();
    const categoria = matchRegraSeta[2].replace(/[.!?]+$/, '').replace(/^["']|["']$/g, '').trim();
    if (termo && categoria) {
      return { acao: 'CriarRegra', termo: termo, categoria: categoria, prioridade: 100 };
    }
  }

  const matchSempre = raw.match(/^sempre\s+(?:categorizar|classificar|colocar)\s+(.+?)\s+(?:como|em|na\s+categoria)\s+(.+?)$/i);
  if (matchSempre) {
    const termo = matchSempre[1].replace(/^["']|["']$/g, '').trim();
    const categoria = matchSempre[2].replace(/[.!?]+$/, '').replace(/^["']|["']$/g, '').trim();
    if (termo && categoria) {
      return { acao: 'CriarRegra', termo: termo, categoria: categoria, prioridade: 100 };
    }
  }

  return null;
}

function executarComandoCategoriaChatV127_(cmd) {
  const context = getFinanceContext_();

  if (cmd.acao === 'ConfirmarSugestaoRegra') {
    let sugestao = null;
    try {
      const raw = CacheService.getScriptCache().get(FINANCE_AI_LAST_RULE_CACHE_KEY_);
      if (raw) sugestao = JSON.parse(raw);
    } catch (e) {}
    if (!sugestao || !sugestao.termo || !sugestao.categoria) {
      return {
        ok: false,
        precisaRevisao: true,
        mensagem: 'Nao encontrei uma sugestao de regra recente. Use: cria regra <termo> -> <categoria>.'
      };
    }
    return criarOuAtualizarRegraCategoriaV127_(sugestao.termo, sugestao.categoria, 100, context);
  }

  if (cmd.acao === 'ListarCategorias') {
    const byType = context.categoriesByType || { receita: [], despesa: [], transferencia: [] };
    const formatarBloco = (titulo, lista) => {
      if (!lista || !lista.length) return '';
      return '**' + titulo + ' (' + lista.length + '):**\n' + lista.map(item => '• ' + item).join('\n');
    };
    const partes = [
      formatarBloco('Despesas', byType.despesa),
      formatarBloco('Receitas', byType.receita),
      formatarBloco('Transferencias', byType.transferencia)
    ].filter(Boolean);
    return {
      ok: true,
      mensagem: partes.length ? partes.join('\n\n') : 'Nenhuma categoria ativa encontrada.'
    };
  }

  if (cmd.acao === 'ListarRegras') {
    const rules = (context.categoryRules || []).slice().sort((a, b) => b.prioridade - a.prioridade);
    if (!rules.length) {
      return { ok: true, mensagem: 'Nenhuma regra ativa cadastrada em RegrasCategorias.' };
    }
    const linhas = rules.slice(0, 25).map(r => '[' + r.prioridade + '] "' + r.textoContem + '" -> ' + r.categoria);
    const extra = rules.length > 25 ? '\n... e mais ' + (rules.length - 25) + ' regras.' : '';
    return {
      ok: true,
      mensagem: 'Regras ativas (' + rules.length + '):\n' + linhas.join('\n') + extra
    };
  }

  if (cmd.acao === 'CriarCategoria') {
    return criarCategoriaPlanilhaV127_(cmd.tipo, cmd.nome);
  }

  if (cmd.acao === 'DesativarCategoria') {
    return desativarCategoriaPlanilhaV127_(cmd.nome);
  }

  if (cmd.acao === 'CriarRegra') {
    return criarOuAtualizarRegraCategoriaV127_(cmd.termo, cmd.categoria, cmd.prioridade || 100, context);
  }

  if (cmd.acao === 'DesativarRegra') {
    return desativarRegraPlanilhaV127_(cmd.termo);
  }

  if (cmd.acao === 'ReclassificarOutros') {
    const res = reclassificarOutrosV127(!!cmd.aplicar);
    if (!res.totalCandidatos) {
      return { ok: true, mensagem: 'Nenhum lancamento em "Outros" pode ser reclassificado automaticamente com as regras atuais.' };
    }
    const preview = res.alteracoes.slice(0, 10).map(a => '- ' + a.descricao + ' (' + a.de + ' -> ' + a.para + ')').join('\n');
    const sufixo = cmd.aplicar
      ? 'Reclassificacao aplicada em ' + res.totalCandidatos + ' lancamento(s).'
      : 'Previa: ' + res.totalCandidatos + ' lancamento(s) podem ser reclassificados. Para aplicar, responda "reclassificar outros agora".';
    return {
      ok: true,
      mensagem: sufixo + '\n' + preview
    };
  }

  return { ok: false, mensagem: 'Comando de categoria nao reconhecido.' };
}

function criarCategoriaPlanilhaV127_(tipo, nome) {
  const ss = getFinanceSpreadsheet_();
  const sheet = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CATEGORIES);
  configurarCategorias_(sheet);
  const rows = sheet.getDataRange().getValues();
  const nomeNorm = normalizarTexto_(nome);

  for (let i = 1; i < rows.length; i += 1) {
    if (normalizarTexto_(rows[i][1]) === nomeNorm) {
      if (normalizarTexto_(rows[i][2]) === 'nao') {
        sheet.getRange(i + 1, 3).setValue('Sim');
        if (String(rows[i][0] || '') === 'Despesa') {
          const bSheet = ss.getSheetByName(FINANCE_AI.SHEETS.BUDGETS);
          if (bSheet) sincronizarCategoriasOrcamento_(bSheet);
        }
        invalidarFinanceContextCache_();
      SpreadsheetApp.flush();
        return { ok: true, mensagem: 'Categoria "' + rows[i][1] + '" reativada.' };
      }
      return { ok: true, mensagem: 'A categoria "' + rows[i][1] + '" ja existe e esta ativa.' };
    }
  }

  sheet.appendRow([tipo, nome, 'Sim', normalizarTexto_(nome)]);
  if (tipo === 'Despesa') {
    const budgetsSheet = ss.getSheetByName(FINANCE_AI.SHEETS.BUDGETS);
    if (budgetsSheet) sincronizarCategoriasOrcamento_(budgetsSheet);
  }
  invalidarFinanceContextCache_();
      SpreadsheetApp.flush();
  return { ok: true, mensagem: 'Categoria "' + nome + '" (' + tipo + ') criada com sucesso.' };
}

function desativarCategoriaPlanilhaV127_(nome) {
  const ss = getFinanceSpreadsheet_();
  const sheet = ss.getSheetByName(FINANCE_AI.SHEETS.CATEGORIES);
  if (!sheet || sheet.getLastRow() < 2) {
    return { ok: false, mensagem: 'A aba Categorias esta vazia.' };
  }
  const rows = sheet.getDataRange().getValues();
  const nomeNorm = normalizarTexto_(nome);
  for (let i = 1; i < rows.length; i += 1) {
    if (normalizarTexto_(rows[i][1]) === nomeNorm) {
      sheet.getRange(i + 1, 3).setValue('Nao');
      invalidarFinanceContextCache_();
      SpreadsheetApp.flush();
      return { ok: true, mensagem: 'Categoria "' + rows[i][1] + '" desativada.' };
    }
  }
  return { ok: false, precisaRevisao: true, mensagem: 'Categoria "' + nome + '" nao encontrada.' };
}

function criarOuAtualizarRegraCategoriaV127_(termo, categoriaDesejada, prioridade, context) {
  const catNorm = normalizarTexto_(categoriaDesejada);
  const categoriaOficial = ((context && context.categories) || []).find(c => normalizarTexto_(c) === catNorm);
  if (!categoriaOficial) {
    return {
      ok: false,
      precisaRevisao: true,
      mensagem: 'A categoria "' + categoriaDesejada + '" nao esta ativa em Categorias. Crie antes com "criar categoria ' + categoriaDesejada + '".'
    };
  }

  const ss = getFinanceSpreadsheet_();
  const sheet = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CATEGORY_RULES);
  configurarRegrasCategorias_(sheet);
  const rows = sheet.getDataRange().getValues();
  const termoNorm = normalizarTexto_(termo);

  for (let i = 1; i < rows.length; i += 1) {
    if (normalizarTexto_(rows[i][1]) === termoNorm) {
      sheet.getRange(i + 1, 1, 1, 4).setValues([[prioridade, termo, categoriaOficial, 'Sim']]);
      invalidarFinanceContextCache_();
      SpreadsheetApp.flush();
      return { ok: true, mensagem: 'Regra atualizada: "' + termo + '" -> ' + categoriaOficial + ' (prioridade ' + prioridade + ').' };
    }
  }

  sheet.appendRow([prioridade, termo, categoriaOficial, 'Sim']);
  invalidarFinanceContextCache_();
      SpreadsheetApp.flush();
  return { ok: true, mensagem: 'Regra criada: "' + termo + '" -> ' + categoriaOficial + ' (prioridade ' + prioridade + ').' };
}

function desativarRegraPlanilhaV127_(termo) {
  const ss = getFinanceSpreadsheet_();
  const sheet = ss.getSheetByName(FINANCE_AI.SHEETS.CATEGORY_RULES);
  if (!sheet || sheet.getLastRow() < 2) {
    return { ok: false, mensagem: 'A aba RegrasCategorias esta vazia.' };
  }
  const rows = sheet.getDataRange().getValues();
  const termoNorm = normalizarTexto_(termo);
  for (let i = 1; i < rows.length; i += 1) {
    if (normalizarTexto_(rows[i][1]) === termoNorm) {
      sheet.getRange(i + 1, 4).setValue('Nao');
      invalidarFinanceContextCache_();
      SpreadsheetApp.flush();
      return { ok: true, mensagem: 'Regra "' + rows[i][1] + '" desativada.' };
    }
  }
  return { ok: false, precisaRevisao: true, mensagem: 'Regra "' + termo + '" nao encontrada.' };
}

function reclassificarOutrosV127(aplicar) {
  const ss = getFinanceSpreadsheet_();
  const txSheet = ss.getSheetByName(FINANCE_AI.SHEETS.TRANSACTIONS);
  if (!txSheet || txSheet.getLastRow() < 2) {
    return { ok: true, totalCandidatos: 0, alteracoes: [] };
  }

  const context = getFinanceContext_();
  const lastRow = txSheet.getLastRow();
  const lastCol = Math.max(17, txSheet.getLastColumn());
  const values = txSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const alteracoes = [];

  for (let i = 0; i < values.length; i += 1) {
    const row = values[i];
    const tipo = String(row[2] || '').trim();
    const descricao = String(row[3] || '').trim();
    const catAtual = String(row[4] || '').trim();
    const observacao = String(row[10] || '').trim();
    const textoOriginal = String(row[11] || '').trim();
    const favorecido = String(row[16] || '').trim();
    const catNorm = normalizarTexto_(catAtual);

    if (catNorm !== 'outros' && catNorm !== 'outras receitas') {
      continue;
    }

    const res = aplicarPoliticaCategoriaRC3F36_(
      {
        tipo: tipo,
        descricao: descricao,
        categoria: catAtual,
        observacao: observacao,
        favorecido: favorecido
      },
      textoOriginal || descricao,
      context
    );

    if (res && res.ok && res.transacao && normalizarTexto_(res.transacao.categoria) !== catNorm) {
      alteracoes.push({
        linha: i + 2,
        descricao: descricao || textoOriginal,
        de: catAtual,
        para: res.transacao.categoria
      });
      if (aplicar) {
        txSheet.getRange(i + 2, 5).setValue(res.transacao.categoria);
      }
    }
  }

  if (aplicar && alteracoes.length) {
    SpreadsheetApp.flush();
    try {
      atualizarResumoFinanceiro_();
    } catch (e) {
      console.error('Falha ao atualizar resumos apos reclassificacao: ' + e);
    }
  }

  return {
    ok: true,
    aplicado: !!aplicar,
    totalCandidatos: alteracoes.length,
    alteracoes: alteracoes
  };
}

function reclassificarOutrosV127Menu() {
  const res = reclassificarOutrosV127(true);
  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    res.totalCandidatos
      ? 'Reclassificados ' + res.totalCandidatos + ' lancamento(s) que estavam em Outros.'
      : 'Nenhum lancamento em Outros precisou de reclassificacao.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function testarMelhoriasV127() {
  const baseV126 = testarMelhoriasV126();
  const context = {
    accounts: ['Santander', 'Nubank'],
    accountDetails: [{ nome: 'Santander' }, { nome: 'Nubank' }],
    categories: ['Outros', 'Outras receitas', 'Salario', 'Transporte', 'Lazer', 'Pets', 'Mercado', 'Assinaturas'],
    categoriesByType: {
      receita: ['Salario', 'Outras receitas'],
      despesa: ['Outros', 'Transporte', 'Lazer', 'Pets', 'Mercado', 'Assinaturas'],
      transferencia: ['Transferencia entre contas']
    },
    categoryDetails: [
      { tipo: 'Receita', tipoNormalizado: 'receita', nome: 'Salario', palavrasChave: ['salario', 'holerite'] },
      { tipo: 'Despesa', tipoNormalizado: 'despesa', nome: 'Pets', palavrasChave: ['racao', 'petshop'] },
      { tipo: 'Despesa', tipoNormalizado: 'despesa', nome: 'Outros', palavrasChave: [] }
    ],
    categoryRules: [
      { prioridade: 100, textoContem: '99', categoria: 'Transporte' },
      { prioridade: 100, textoContem: 'bar', categoria: 'Lazer' },
      { prioridade: 100, textoContem: 'spotify', categoria: 'Assinaturas' }
    ]
  };

  const testes = [];
  const add = (nome, ok) => testes.push({ nome: nome, ok: !!ok });

  // 1. Palavra-chave da aba Categorias funciona quando nao ha regra explicita
  const petRes = aplicarPoliticaCategoriaRC3F36_(
    { tipo: 'Despesa', descricao: 'Compra de racao', categoria: 'Outros' },
    'paguei 120 de racao no petshop',
    context,
    []
  );
  add('Palavras-chave de Categorias aplicam Pets', petRes.ok && petRes.transacao.categoria === 'Pets');

  // 2. Fronteira de palavra evita falsos positivos ('99' em '19,99' e 'bar' em 'barbearia')
  const falsoPositivoRes = aplicarPoliticaCategoriaRC3F36_(
    { tipo: 'Despesa', descricao: 'Corte na barbearia', categoria: 'Outros' },
    'paguei 19,99 na barbearia',
    context,
    []
  );
  add('Fronteira de palavra bloqueia falso positivo', falsoPositivoRes.ok && falsoPositivoRes.transacao.categoria === 'Outros');

  // 3. RegrasCategorias tem precedencia sobre Assinaturas
  const regraSobreAssinatura = aplicarPoliticaCategoriaRC3F36_(
    { tipo: 'Despesa', descricao: 'Spotify', categoria: 'Outros' },
    'paguei spotify',
    context,
    [{ servico: 'Spotify', categoria: 'Lazer', status: 'Ativa' }]
  );
  add('RegrasCategorias vence Assinaturas', regraSobreAssinatura.ok && regraSobreAssinatura.transacao.categoria === 'Assinaturas');

  // 4. Despesa nao aceita categoria de Receita
  const tipoIncompativel = aplicarPoliticaCategoriaRC3F36_(
    { tipo: 'Despesa', descricao: 'Ajuste', categoria: 'Salario' },
    'gastei 50 reais',
    context,
    []
  );
  add('Validacao por tipo impede Salario em Despesa', tipoIncompativel.ok && tipoIncompativel.transacao.categoria === 'Outros');

  // 5. Comandos de gestao de categorias/regras pelo chat
  const cmdRegra = interpretarComandoCategoriaChatV127_('cria regra assai -> Mercado');
  add('Chat interpreta criacao de regra', cmdRegra && cmdRegra.acao === 'CriarRegra' && cmdRegra.termo === 'assai' && cmdRegra.categoria === 'Mercado');

  const cmdCat = interpretarComandoCategoriaChatV127_('criar categoria Despesa Academia');
  add('Chat interpreta criacao de categoria', cmdCat && cmdCat.acao === 'CriarCategoria' && cmdCat.tipo === 'Despesa' && cmdCat.nome === 'Academia');

  const cmdList = interpretarComandoCategoriaChatV127_('listar categorias');
  const cmdListSing = interpretarComandoCategoriaChatV127_('listar categoria');
  add('Chat interpreta listagem de categorias', cmdList && cmdList.acao === 'ListarCategorias' && cmdListSing && cmdListSing.acao === 'ListarCategorias');

  // 6. Sugestao de aprendizado pos-edicao
  const dica = sugerirRegraAposEdicaoCategoriaV127_(
    { categoria: 'Outros' },
    { categoria: 'Pets', favorecido: 'Cobasi', descricao: 'Pagamento para Cobasi' },
    context
  );
  add('Edicao de categoria sugere regra automatica', dica.includes('Cobasi') && dica.includes('Pets'));

  const resultado = {
    ok: baseV126.ok && testes.every(t => t.ok),
    v126: baseV126,
    aprovados: testes.filter(t => t.ok).length,
    total: testes.length,
    testes: testes
  };
  console.log(JSON.stringify(resultado));
  return resultado;
}

// ===================================================================
// v1.2.8 — ALERTAS PROATIVOS NO TELEGRAM
// ===================================================================

const FINANCE_AI_TELEGRAM_SENT_PROP_V128_ = 'FINANCE_AI_TELEGRAM_SENT_ALERTS_V128';

function escaparHtmlTelegramV128_(texto) {
  return String(texto || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function obterConfigTelegramV128_() {
  if (typeof PropertiesService === 'undefined' || !PropertiesService.getScriptProperties) {
    return { ok: false, token: '', chatId: '', motivo: 'PropertiesService indisponivel.' };
  }
  const props = PropertiesService.getScriptProperties();
  const token = String(props.getProperty('TELEGRAM_TOKEN') || '').trim();
  const chatId = String(props.getProperty('TELEGRAM_CHAT_ID') || '').trim();
  if (!token || !chatId) {
    return {
      ok: false,
      token: token,
      chatId: chatId,
      motivo: 'TELEGRAM_TOKEN ou TELEGRAM_CHAT_ID nao configurado em Script Properties.'
    };
  }
  return { ok: true, token: token, chatId: chatId };
}

function enviarMensagemTelegramProativaV128_(htmlText) {
  const cfg = obterConfigTelegramV128_();
  if (!cfg.ok) {
    return { ok: false, enviado: false, motivo: cfg.motivo };
  }

  const url = 'https://api.telegram.org/bot' + cfg.token + '/sendMessage';
  const payload = {
    chat_id: cfg.chatId,
    text: String(htmlText || '').slice(0, 4090),
    parse_mode: 'HTML',
    disable_web_page_preview: true
  };

  try {
    const resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    const code = resp.getResponseCode();
    if (code >= 200 && code < 300) {
      return { ok: true, enviado: true, statusCode: code };
    }
    return {
      ok: false,
      enviado: false,
      statusCode: code,
      motivo: 'Telegram API HTTP ' + code + ': ' + resp.getContentText()
    };
  } catch (e) {
    return {
      ok: false,
      enviado: false,
      motivo: String(e && e.message ? e.message : e)
    };
  }
}

function assinaturaAlertaTelegramV128_(alerta) {
  const id = String((alerta && alerta.id) || '').trim();
  const prioridade = String((alerta && alerta.prioridade) || '').trim();
  const titulo = String((alerta && alerta.titulo) || '').trim();
  const detalhe = String((alerta && (alerta.detalhe || alerta.descricao || alerta.mensagem)) || '').trim();
  return [id, prioridade, titulo, detalhe].join('::');
}

function filtrarAlertasParaEnvioTelegramV128_(alertas, registroEnvios, agoraMs, opcoes) {
  const opts = opcoes || {};
  const forcar = !!opts.forcar;
  const janelaMs = Number(opts.janelaDeduplicacaoMs || 24 * 60 * 60 * 1000);
  const prioridadesAceitas = Array.isArray(opts.prioridades)
    ? new Set(opts.prioridades.map(p => normalizarTexto_(p)))
    : new Set(['alta', 'media']);

  const historico = Object.assign({}, registroEnvios || {});
  const selecionados = [];

  (Array.isArray(alertas) ? alertas : []).forEach(alerta => {
    if (!alerta || normalizarTexto_(alerta.status) !== 'ativo') return;
    const prioNorm = normalizarTexto_(alerta.prioridade);
    if (!forcar && !prioridadesAceitas.has(prioNorm)) return;

    const chave = assinaturaAlertaTelegramV128_(alerta);
    const ultimoEnvio = Number(historico[chave] || 0);
    if (forcar || !ultimoEnvio || (agoraMs - ultimoEnvio) >= janelaMs) {
      selecionados.push(alerta);
      historico[chave] = agoraMs;
    }
  });

  // Limpa entradas antigas (> 7 dias) para nao inflar Script Properties.
  const limiteLimpeza = agoraMs - (7 * 24 * 60 * 60 * 1000);
  Object.keys(historico).forEach(k => {
    if (Number(historico[k] || 0) < limiteLimpeza) {
      delete historico[k];
    }
  });

  return {
    selecionados: selecionados,
    novoHistorico: historico
  };
}

function montarMensagemAlertasTelegramV128_(alertas) {
  const lista = Array.isArray(alertas) ? alertas : [];
  if (!lista.length) return '';

  const ordenados = lista.slice().sort((a, b) => {
    const peso = p => (normalizarTexto_(p) === 'alta' ? 3 : (normalizarTexto_(p) === 'media' ? 2 : 1));
    return peso(b.prioridade) - peso(a.prioridade);
  });

  const exibidos = ordenados.slice(0, 8);
  const linhas = ['<b>Finance AI Lite — Alertas Financeiros</b>', ''];

  exibidos.forEach(item => {
    const prio = String(item.prioridade || 'Media').toUpperCase();
    const icone = normalizarTexto_(item.prioridade) === 'alta' ? '[ALTA]' : '[MEDIA]';
    const titulo = escaparHtmlTelegramV128_(item.titulo || item.tipo || 'Alerta');
    const detalhe = escaparHtmlTelegramV128_(item.detalhe || item.descricao || item.mensagem || '');
    const acao = escaparHtmlTelegramV128_(item.acaoRecomendada || item.recomendacao || '');

    linhas.push(icone + ' <b>' + titulo + '</b> (' + escaparHtmlTelegramV128_(prio) + ')');
    if (detalhe) linhas.push('• ' + detalhe);
    if (acao) linhas.push('<i>Acao: ' + acao + '</i>');
    linhas.push('');
  });

  if (ordenados.length > exibidos.length) {
    linhas.push('<i>... e mais ' + (ordenados.length - exibidos.length) + ' alerta(s) ativo(s) na aba Alertas.</i>');
  }

  return linhas.join('\n').trim();
}

function lerHistoricoEnviosTelegramV128_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(FINANCE_AI_TELEGRAM_SENT_PROP_V128_);
    return raw ? JSON.parse(raw) : {};
  } catch (e) {
    return {};
  }
}

function salvarHistoricoEnviosTelegramV128_(historico) {
  try {
    PropertiesService.getScriptProperties().setProperty(
      FINANCE_AI_TELEGRAM_SENT_PROP_V128_,
      JSON.stringify(historico || {})
    );
  } catch (e) {}
}

function enviarAlertasProativosTelegramV128_(opcoes) {
  const opts = opcoes || {};
  const ss = getFinanceSpreadsheet_();
  const sheet = ss.getSheetByName(FINANCE_AI.SHEETS.ALERTS);
  const alertas = lerCentralAlertasV42_(sheet);
  const agoraMs = Date.now();
  const historico = lerHistoricoEnviosTelegramV128_();

  const filtro = filtrarAlertasParaEnvioTelegramV128_(alertas, historico, agoraMs, opts);
  if (!filtro.selecionados.length) {
    return {
      ok: true,
      enviado: false,
      quantidade: 0,
      motivo: 'Nenhum alerta novo ou elegivel para envio.'
    };
  }

  const mensagemHtml = montarMensagemAlertasTelegramV128_(filtro.selecionados);
  const envio = enviarMensagemTelegramProativaV128_(mensagemHtml);

  if (envio.ok && envio.enviado) {
    salvarHistoricoEnviosTelegramV128_(filtro.novoHistorico);
  }

  return Object.assign({}, envio, {
    quantidade: filtro.selecionados.length
  });
}

function enviarAlertasProativosTelegramAgoraV128() {
  sincronizarCentralAlertasV42_();
  const res = enviarAlertasProativosTelegramV128_({ forcar: true });
  SpreadsheetApp.getUi().alert(
    'Finance AI Lite — Telegram',
    res.enviado
      ? 'Enviado(s) ' + res.quantidade + ' alerta(s) para o Telegram.'
      : ('Nenhum alerta enviado: ' + (res.motivo || 'sem alertas ativos.')),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
  return res;
}

function interpretarComandoTelegramAlertasV128_(texto) {
  const t = normalizarTexto_(texto);
  if (!t) return null;
  if (/^(?:enviar|mandar)\s+alertas?\s+(?:no|pro|para\s+o)\s+telegram\.?$/i.test(t)) {
    return { acao: 'EnviarAlertasTelegram', forcar: true };
  }
  if (/^(?:quais\s+(?:sao\s+)?os\s+)?alertas\s+ativos\??$/i.test(t)) {
    return { acao: 'ListarAlertasAtivos' };
  }
  return null;
}

function executarComandoTelegramAlertasV128_(cmd) {
  if (cmd.acao === 'EnviarAlertasTelegram') {
    sincronizarCentralAlertasV42_();
    const res = enviarAlertasProativosTelegramV128_({ forcar: !!cmd.forcar });
    return {
      ok: res.ok,
      mensagem: res.enviado
        ? 'Enviados ' + res.quantidade + ' alerta(s) para o Telegram.'
        : 'Nenhum alerta enviado: ' + (res.motivo || 'sem alertas elegiveis.')
    };
  }

  if (cmd.acao === 'ListarAlertasAtivos') {
    const ss = getFinanceSpreadsheet_();
    const alertas = lerCentralAlertasV42_(ss.getSheetByName(FINANCE_AI.SHEETS.ALERTS))
      .filter(a => normalizarTexto_(a.status) === 'ativo');
    if (!alertas.length) {
      return { ok: true, mensagem: 'Nenhum alerta ativo no momento.' };
    }
    const linhas = alertas.slice(0, 10).map(a => '[' + a.prioridade + '] ' + (a.titulo || a.tipo));
    return { ok: true, mensagem: 'Alertas ativos (' + alertas.length + '):\n' + linhas.join('\n') };
  }

  return null;
}

function testarMelhoriasV128() {
  const baseV127 = testarMelhoriasV127();
  const testes = [];
  const add = (nome, ok) => testes.push({ nome: nome, ok: !!ok });

  // 1. Escape HTML seguro para Telegram
  const escaped = escaparHtmlTelegramV128_('Gasto <Mercado> & "Lazer" > 80%');
  add('Escape HTML Telegram funciona', escaped === 'Gasto &lt;Mercado&gt; &amp; "Lazer" &gt; 80%');

  // 2. Deduplicacao evita spam dentro de 24h e filtra Baixa por padrao
  const agora = 1700000000000;
  const alertasMock = [
    { id: 'A1', status: 'Ativo', prioridade: 'Alta', titulo: 'Orcamento Mercado em 92%', detalhe: 'R$ 920 de R$ 1.000' },
    { id: 'A2', status: 'Ativo', prioridade: 'Baixa', titulo: 'Aviso leve', detalhe: 'Informativo' },
    { id: 'A3', status: 'Resolvido', prioridade: 'Alta', titulo: 'Resolvido', detalhe: 'Nao deve enviar' }
  ];

  const passo1 = filtrarAlertasParaEnvioTelegramV128_(alertasMock, {}, agora, {});
  add('Envia Alta e ignora Baixa/Resolvido', passo1.selecionados.length === 1 && passo1.selecionados[0].id === 'A1');

  const passo2 = filtrarAlertasParaEnvioTelegramV128_(alertasMock, passo1.novoHistorico, agora + 3600000, {});
  add('Deduplicacao bloqueia reenvio em 1h', passo2.selecionados.length === 0);

  const passo3 = filtrarAlertasParaEnvioTelegramV128_(alertasMock, passo1.novoHistorico, agora + (25 * 3600000), {});
  add('Permite reenvio apos 24h', passo3.selecionados.length === 1);

  // 3. Formatacao HTML da mensagem
  const msg = montarMensagemAlertasTelegramV128_(passo1.selecionados);
  add('Mensagem HTML contem cabecalho e titulo', msg.includes('<b>Finance AI Lite') && msg.includes('Orcamento Mercado em 92%'));

  // 4. Comando de chat
  const cmd = interpretarComandoTelegramAlertasV128_('enviar alertas no telegram');
  add('Chat interpreta envio de alertas Telegram', cmd && cmd.acao === 'EnviarAlertasTelegram');

  const resultado = {
    ok: baseV127.ok && testes.every(t => t.ok),
    v127: baseV127,
    aprovados: testes.filter(t => t.ok).length,
    total: testes.length,
    testes: testes
  };
  console.log(JSON.stringify(resultado));
  return resultado;
}

function testarMelhoriasV129() {
  const baseV128 = testarMelhoriasV128();
  const testes = [];
  const add = (nome, ok) => testes.push({ nome: nome, ok: !!ok });

  // Testa cache em memoria de getFinanceContext_ e invalidacao
  const anterior = FINANCE_AI_CONTEXT_CACHE_;
  const mockCtx = { accounts: ['Teste'], accountDetails: [], cards: [], categories: ['Outros'], categoryDetails: [], categoriesByType: { receita: [], despesa: ['Outros'], transferencia: [] }, categoryRules: [] };
  FINANCE_AI_CONTEXT_CACHE_ = mockCtx;
  const hit = getFinanceContext_();
  add('getFinanceContext_ retorna cache em memoria', hit === mockCtx);
  invalidarFinanceContextCache_();
  add('invalidarFinanceContextCache_ limpa cache', FINANCE_AI_CONTEXT_CACHE_ === null);
  FINANCE_AI_CONTEXT_CACHE_ = anterior;

  const resultado = {
    ok: baseV128.ok && testes.every(t => t.ok),
    v128: baseV128,
    aprovados: testes.filter(t => t.ok).length,
    total: testes.length,
    testes: testes
  };
  console.log(JSON.stringify(resultado));
  return resultado;
}

