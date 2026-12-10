function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput('OK');
    }

    const update = JSON.parse(e.postData.contents);
    const updateId = String(update.update_id || '');
    const props = PropertiesService.getScriptProperties();

    // 1. Idempotência persistente: evita reenvio por 302 Found ou timeout
    if (updateId) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const recentRaw = props.getProperty('TG_RECENT_UPDATES') || '[]';
        const recent = JSON.parse(recentRaw);
        if (recent.indexOf(updateId) !== -1) {
          return ContentService.createTextOutput('OK');
        }
        recent.push(updateId);
        props.setProperty('TG_RECENT_UPDATES', JSON.stringify(recent.slice(-50)));
      } finally {
        lock.releaseLock();
      }
    }

    const token = String(props.getProperty('TELEGRAM_TOKEN') || '').trim();
    const allowedChatId = String(props.getProperty('TELEGRAM_CHAT_ID') || '').trim();

    let chatId = '';
    let textoEntrada = '';

    // 2. Trata clique nos botões inline (Confirmar / Cancelar)
    if (update.callback_query) {
      const cb = update.callback_query;
      chatId = String(cb.message && cb.message.chat ? cb.message.chat.id : '');
      if (chatId !== allowedChatId) { console.warn('TelegramBot Unauthorized chatId:', chatId); return ContentService.createTextOutput('Unauthorized'); }

      responderCallbackTelegram_(token, cb.id);
      textoEntrada = String(cb.data || '').trim(); // "CONFIRMAR" ou "CANCELAR"
    } else if (update.message && update.message.chat) {
      const msg = update.message;
      chatId = String(msg.chat.id);
      if (chatId !== allowedChatId) { console.warn('TelegramBot Unauthorized chatId:', chatId); return ContentService.createTextOutput('Unauthorized'); }

      if (msg.text) {
        textoEntrada = msg.text.trim();
      } else if (msg.voice || msg.audio) {
        const fileId = (msg.voice || msg.audio).file_id;
        const blob = baixarArquivoTelegram_(token, fileId);
        textoEntrada = extrairTextoComGemini_(
          blob,
          'Transcreva fielmente este áudio em português sobre finanças, mantendo valores, datas, cartões e categorias.'
        );
      } else if (msg.photo && msg.photo.length > 0) {
        const fileId = msg.photo[msg.photo.length - 1].file_id;
        const blob = baixarArquivoTelegram_(token, fileId);
        textoEntrada = extrairTextoComGemini_(
          blob,
          'Extraia deste comprovante uma frase única de lançamento financeiro (ex: "Gastei R$ 50,00 no Mercado X via Pix no dia DD/MM/AAAA").'
        );
      }
    } else {
      return ContentService.createTextOutput('OK');
    }

    if (!textoEntrada) {
      enviarMensagemTelegram_(token, chatId, 'Não consegui ler a mensagem. Envie texto, áudio ou foto.');
      return ContentService.createTextOutput('OK');
    }

    // 3. Chama a engine principal do Finance AI Lite
    const requestId = 'tg-' + (updateId || Date.now());
    const sessionId = 'telegram-' + chatId;
    console.log('TG doPost entrada:', { updateId: updateId, chatId: chatId, textoEntrada: textoEntrada });
    const response = processarMensagemWeb(textoEntrada, requestId, sessionId);
    console.log('TG engine response:', { ok: response && response.ok, temMensagem: !!(response && response.mensagem), natureza: response && response.natureza });

    const textoResposta =
      response && response.mensagem
        ? String(response.mensagem)
        : 'Solicitação processada, mas não houve retorno de mensagem.';

    // 4. Se precisar de confirmação, envia botões clicáveis no Telegram
    const botoes =
      response && response.precisaConfirmacao
        ? {
            inline_keyboard: [[
              { text: 'Confirmar', callback_data: 'CONFIRMAR' },
              { text: 'Cancelar', callback_data: 'CANCELAR' }
            ]]
          }
        : null;

    enviarMensagemTelegram_(token, chatId, textoResposta, botoes);
    return ContentService.createTextOutput('OK');
  } catch (err) {
    console.error('Erro no doPost Telegram:', err);
    return ContentService.createTextOutput('OK');
  }
}

function formatarParaTelegramHtml_(texto) {
  return String(texto || '')
    .replace(/&/g, '&' + 'amp;')
    .replace(/</g, '&' + 'lt;')
    .replace(/>/g, '&' + 'gt;')
    .replace(/\*\*(.+?)\*\*/gs, '<b>$1</b>');
}

function enviarMensagemTelegram_(token, chatId, texto, replyMarkup) {
  const url = `https://api.telegram.org/bot${token}/sendMessage`;
  const payload = {
    chat_id: chatId,
    text: formatarParaTelegramHtml_(texto),
    parse_mode: 'HTML'
  };
  if (replyMarkup) {
    payload.reply_markup = replyMarkup;
  }

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  console.log('TG sendMessage HTTP:', res.getResponseCode());

  if (res.getResponseCode() !== 200) {
    console.warn('Telegram sendMessage HTML falhou:', res.getResponseCode(), res.getContentText());
    const fallbackPayload = {
      chat_id: chatId,
      text: String(texto || '')
    };
    if (replyMarkup) fallbackPayload.reply_markup = replyMarkup;
    const fallbackRes = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(fallbackPayload),
      muteHttpExceptions: true
    });
    if (fallbackRes.getResponseCode() !== 200) {
      console.error('Telegram sendMessage fallback falhou:', fallbackRes.getResponseCode(), fallbackRes.getContentText());
    }
  }
}

function responderCallbackTelegram_(token, callbackQueryId) {
  UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/answerCallbackQuery`, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ callback_query_id: callbackQueryId }),
    muteHttpExceptions: true
  });
}

function baixarArquivoTelegram_(token, fileId) {
  const infoRes = UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/getFile?file_id=${fileId}`);
  const info = JSON.parse(infoRes.getContentText());
  const filePath = info.result.file_path;
  return UrlFetchApp.fetch(`https://api.telegram.org/file/bot${token}/${filePath}`).getBlob();
}

function extrairTextoComGemini_(blob, instrucao) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`;

  const payload = {
    contents: [{
      parts: [
        { text: instrucao },
        {
          inlineData: {
            mimeType: blob.getContentType(),
            data: Utilities.base64Encode(blob.getBytes())
          }
        }
      ]
    }]
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const json = JSON.parse(res.getContentText());
  return json?.candidates?.[0]?.content?.parts?.[0]?.text?.trim() || '';
}

function testarEngineTelegram() {
  const res = processarMensagemWeb('quanto gastei esse mês?', 'tg-teste-1', 'telegram-6579597705');
  Logger.log(JSON.stringify(res));
}