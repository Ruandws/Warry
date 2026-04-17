// ==UserScript==
// @name         Planner → Outlook Email Generator
// @match        https://teams.microsoft.com/*
// @match        https://tasks.office.com/*
// @grant        none
// ==/UserScript==

// Fabricantes suportados e seus destinos. Se precisar adicionar mais, basta incluir aqui seguindo o mesmo formato
const FABRICANTE_CONFIG = {
  POSITIVO: {
    to: 'suporte.positivo@empresa.com',
    subject: (dados) => `[Suporte] ${dados.hostname} - ${dados.problema}`,
    body: (dados) =>
      `Serial: ${dados.serial}\nHostname: ${dados.hostname}\n` +
      `Fabricante: POSITIVO\nProblema: ${dados.problema}\n` +
      `Técnico: ${dados.tecnico}`,
  },
  DATEN: {
    to: 'suporte.daten@empresa.com',
    subject: (dados) => `[Daten RMA] ${dados.serial} - ${dados.hostname}`,
    body: (dados) =>
      `Solicitação de suporte Daten\n\nSerial: ${dados.serial}\n` +
      `Hostname: ${dados.hostname}\nProblema: ${dados.problema}\n` +
      `Responsável: ${dados.tecnico}`,
  },
};
//Se não encontrar o fabricante, lança um erro para o usuário
function resolveConfig(fabricante) {
  const key = fabricante.trim().toUpperCase();
  if (!FABRICANTE_CONFIG[key]) {
    throw new Error(`Fabricante desconhecido: "${fabricante}"`);
  }
  return FABRICANTE_CONFIG[key];
}

/**
 * Parser da descrição da tarefa, extrai os campos necessários para montar o e-mail
 * Extrai os campos do template da descrição da tarefa.
 * @param {string} texto - Conteúdo bruto da descrição
 * @returns {{ serial, hostname, fabricante, problema, tecnico }}
 */
function parseDescricao(texto) {
  const extrair = (campo) => {
    const match = texto.match(new RegExp(`${campo}:\\s*(.+)`, 'i'));
    return match ? match[1].trim() : '';
  };

  const dados = {
    serial:     extrair('SERIAL'),
    hostname:   extrair('HOSTNAME'),
    fabricante: extrair('FABRICANTE'),
    problema:   extrair('PROBLEMA'),
    tecnico:    extrair('TECNICO'),
  };

  const faltando = Object.entries(dados)
    .filter(([, v]) => !v)
    .map(([k]) => k);

  if (faltando.length > 0) {
    throw new Error(`Campos obrigatórios vazios: ${faltando.join(', ')}`);
  }

  return dados;
}

/**
 * Aguarda elemento de descrição carregar em página SPA (Teams Web) com timeout
 * 
 * Teams é um Single Page Application que muda o HTML dinamicamente.
 * Simplesmente fazer querySelector() pode falhar se a tarefa ainda está carregando.
 * 
 * Solução: usar MutationObserver + timeout para aguardar o elemento aparecer:
 * 1. Tenta encontrar imediatamente (pode já estar pronto)
 * 2. Se não encontrou, observa mudanças no DOM
 * 3. Aguarda até 5 segundos para o elemento aparecer
 * 4. Se passar do timeout, lança erro descritivo
 * 
 * Browsers: funciona em Chrome 147+, Firefox, Edge, Safari
 * 
 * @param {number} timeout - Tempo máximo de espera em ms (padrão: 5000)
 * @returns {Promise<string>} Texto da descrição da tarefa
 */
async function lerDescricaoDom(timeout = 5000) {
  const selectors = [
    '[data-tid="task-description"] .ql-editor',
    '.task-detail-description',
    '[class*="description"] .ql-editor',
  ];

  return new Promise((resolve, reject) => {
    let timeoutId;
    let observer;

    const buscarElemento = () => {
      for (const sel of selectors) {
        const el = document.querySelector(sel);
        if (el && (el.innerText || el.textContent)?.trim()) {
          clearTimeout(timeoutId);
          if (observer) observer.disconnect();
          resolve(el.innerText || el.textContent);
          return;
        }
      }
    };

    // Tenta encontrar imediatamente (tarefa já estava no DOM)
    buscarElemento();

    // Se não encontrou, observa mudanças no DOM (tarefa ainda está carregando)
    observer = new MutationObserver(buscarElemento);
    observer.observe(document.body, { childList: true, subtree: true });

    timeoutId = setTimeout(() => {
      observer.disconnect();
      reject(new Error('Timeout: descrição da tarefa não foi encontrada após ' + timeout + 'ms'));
    }, timeout);
  });
}

/**
 * Valida e trunca body se URL exceder limite prático do Outlook
 * @param {string} body - Corpo do e-mail original
 * @param {string} to - Destinatário
 * @param {string} subject - Assunto
 * @returns {{ bodyFinal: string, aviso: string|null }}
 */
function validarETruncaturaUrlBody(body, to, subject) {
  const URL_LIMIT = 2000;
  const base = 'https://outlook.office.com/mail/deeplink/compose?';
  const params = new URLSearchParams({ to, subject, body });
  const urlFinal = base + params.toString();

  let aviso = null;
  let bodyFinal = body;

  if (urlFinal.length > URL_LIMIT) {
    const excesso = urlFinal.length - URL_LIMIT;
    const novoComprimento = Math.max(100, body.length - excesso - 50);
    bodyFinal = body.substring(0, novoComprimento) + '\n[...]';
    aviso = `⚠️ E-mail muito longo! Body truncado de ${body.length} → ${bodyFinal.length} chars.`;
  }

  return { bodyFinal, aviso };
}

/**
 * Gerador de URL Outlook com validação de comprimento
 * 
 * ⚠️ IMPORTANTE: Mesmo navegadores modernos (Chrome 147+, Firefox recentes) têm limite de URL!
 * - Padrão HTTP: máximo 2083 caracteres (RFC 2616)
 * - Outlook Web limite prático: ~2000 chars (segurança)
 * - URLSearchParams encoda automaticamente, aumentando tamanho
 * 
 * Exemplo: body com 500+ chars pode resultar em URL > 2000 caracteres
 * Para evitar o email ser "cortado", validamos e truncamos se necessário.
 * 
 * @param {Object} dados - {to, subject, body}
 * @returns {string} URL gerada
 */
function gerarUrlOutlook({ to, subject, body }) {
  const base = 'https://outlook.office.com/mail/deeplink/compose';
  const params = new URLSearchParams({ to, subject, body });
  const url = `${base}?${params.toString()}`;

  if (url.length > 2083) {
    console.warn('⚠️ URL excede 2083 chars (limite HTTP padrão):', url.length + ' chars');
  } else if (url.length > 1800) {
    console.warn('⚠️ URL próxima do limite ~2000 chars:', url.length + ' chars');
  }

  return url;
}


/**
 * BOTÃO ENTRY POINT - Inicia a automação de geração de e-mail
 * 
 * Fluxo:
 * 1. Usuário clica no botão
 * 2. Desabilitamos o botão para evitar cliques duplicados
 * 3. Aguardamos (await) a descrição carregar (até 5s)
 * 4. Parseamos os dados
 * 5. Resolvemos a configuração do fabricante
 * 6. Validamos o tamanho da URL e truncamos se necessário
 * 7. Abrimos Outlook com os dados
 * 8. Se erro: mostramos mensagem descritiva
 * 9. Finalmente: reabilitamos o botão
 */
(function () {
  'use strict';

  function injetarBotao() {
    if (document.getElementById('btn-gerar-email')) return;

    const btn = document.createElement('button');
    btn.id = 'btn-gerar-email';
    btn.textContent = '📧 Gerar e-mail';
    btn.style.cssText = 'margin:8px;padding:6px 14px;cursor:pointer;border-radius:4px;';

    // Event listener é async para poder usar await
    btn.addEventListener('click', async () => {
      try {
        btn.disabled = true;
        btn.textContent = '⏳ Aguardando...';

        // Aguarda a descrição carregar (MutationObserver + timeout 5s)
        const texto = await lerDescricaoDom(5000);
        const dados = parseDescricao(texto);
        const config = resolveConfig(dados.fabricante);
        let bodyRaw = config.body(dados);

        // Valida e trunca se URL ficar > 2000 chars
        const { bodyFinal, aviso } = validarETruncaturaUrlBody(
          bodyRaw,
          config.to,
          config.subject(dados)
        );

        if (aviso) {
          console.warn(aviso);
        }

        const payload = {
          to:      config.to,
          subject: config.subject(dados),
          body:    bodyFinal,
        };

        const url = gerarUrlOutlook(payload);
        window.open(url, '_blank');
      } catch (err) {
        alert(`❌ Erro ao gerar e-mail:\n${err.message}`);
      } finally {
        btn.disabled = false;
        btn.textContent = '📧 Gerar e-mail';
      }
    });

    // Aguarda o painel de detalhes da task estar disponível
    const target = document.querySelector('.task-detail-header, [data-tid="task-title"]');
    if (target) target.after(btn);
  }

  // Observa o DOM do SPA para injetar o botão quando a tarefa aparecer
  const observer = new MutationObserver(() => injetarBotao());
  observer.observe(document.body, { childList: true, subtree: true });
})();