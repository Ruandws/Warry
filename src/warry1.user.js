// Funções criadas: fabricantesConfig(), formatarFabricante() extrairDadosTask(), validarDados(), gerarMensagem(), criarURLOutlook(),abrirOutlook(), criarBotaoUI(), executarFluxo()

/** Considerações Iniciais:
 * Como o Teams é dinâmico (por ser Single Page Application) e carrega devagar, há a mudança de DOM. Verificar como tratar isto
 * Padronizar Formato da descrição na Task : Isso dá pra resolver com modelo de nota no GLPI.
 * Tratamento de múltiplos fabricantes (Sensitive Case, variações de nome, etc), com suporte a varições comuns
 * Logs para debug : Utilização logs, console.log para cada tratativa. 
*/ 

//Esqueleto da Automação : Base do Tampermonkey -> Ao abrir o Teams, Script Carrega e começa a observar Tasks. Quando Task é aberta,
// ==UserScript==
// @name         Automação Chamado Fabricante
// @namespace    automacao.n1.fabricante
// @version      1.0
// @description  Cria email automático para fabricante via Planner
// @match        https://teams.microsoft.com/*
// @grant        none
// ==/UserScript==

(function () {

    'use strict';

    console.log("Script automação fabricante carregado.");

    // INICIAR OBSERVAÇÃO
    esperarTaskAbrir();

})();




/* Oque faz?
*Guarda : E-mails dos fabricantes, assunto padrão, mensagem padrão(email) e campos dinâmicos (n/s, descrição do problema, técnico etc)
*/ 
function fabricantesConfig() {

    return {
        daten: {
            email: "atendimento.governo@daten.com.br",

            assunto: "Abertura de chamado - Equipamento Daten",

            template: `
Número de Série do equipamento Daten: {{serial}}

Hostname: {{hostname}}

Defeito apresentado detalhado:
{{problema}}

Endereço:
Setor de Grandes Áreas Norte 605 - Asa Norte, Brasília - DF, 70840-901
Administração, 1º Andar, Sala 101

Nome da pessoa de contato:
{{tecnico}}

Telefone de contato:
2028-5030

Horário de expediente do órgão:
08hrs à 12h - 14h à 18h
`
        },

        positivo: {
            email: "positivo.alfa@positivo.com.br",

            assunto: "Abertura de chamado - Equipamento Positivo",

            template: `
Número de Série do equipamento Positivo: {{serial}}

Hostname: {{hostname}}

Defeito apresentado detalhado:
{{problema}}

Endereço:
Setor de Grandes Áreas Norte 605 - Asa Norte, Brasília - DF, 70840-901
Administração, 1º Andar, Sala 101

Nome da pessoa de contato:
{{tecnico}}

Telefone de contato:
61 2028-5030

Horário de expediente do órgão:
08hrs à 12h - 14h à 18hr
`
        }

    };

}

formatarFabricante()


/* Oque faz?
* Lê o Texto da Descrição Task. Procura cada campo, extrai valor e guarda em objeto.
*/ 
function extrairDadosTask() {

    console.log("Extraindo dados da task...");

    // PASSO 1 — pegar descrição da task. Este é um chute, tem que verificar certinho Inspecionando.
    let descricaoElemento = document.querySelector('[data-testid="task-notes"]');

    if (!descricaoElemento) {
        alert("Descrição da task não encontrada.");
        return null;
    }

    let texto = descricaoElemento.innerText;

    console.log("Texto encontrado:");
    console.log(texto);

    // PASSO 2 — extrair dados via regex

    let hostname = texto.match(/Hostname:\s*(.*)/i)?.[1]?.trim();
    let serial = texto.match(/SerialNumber:\s*(.*)/i)?.[1]?.trim();
    let fabricante = texto.match(/Fabricante:\s*(.*)/i)?.[1]?.trim();
    let problema = texto.match(/Problema:\s*(.*)/i)?.[1]?.trim();
    let tecnico = texto.match(/Tecnico:\s*(.*)/i)?.[1]?.trim();

    // PASSO 3 — montar objeto

    let dados = {
        hostname,
        serial,
        fabricante,
        problema,
        tecnico
    };

    console.log("Dados extraídos:");
    console.log(dados);

    return dados;

}


/* Oque faz?
* Confere se todos os campos estão presentes. Se faltar algo, para tudo.
*/ 
function validarDados(dados) {

    console.log("Validando dados...");

    if (!dados) {
        alert("Erro: Nenhum dado recebido.");
        return false;
    }

    // Lista de campos obrigatórios
    let camposObrigatorios = [
        "hostname",
        "serial",
        "fabricante",
        "problema",
        "tecnico"
    ];

    // Verificar campo por campo
    for (let campo of camposObrigatorios) {

        if (!dados[campo] || dados[campo].trim() === "") {

            alert("Campo obrigatório faltando: " + campo);

            console.log("Campo faltando:", campo);

            return false;
        }
    }

    console.log("Dados válidos.");

    return true;

}

/* Oque faz?
* Une template dos fabricantes + dados extraídos
*/ 
function gerarMensagem(dados) {

    console.log("Gerando mensagem...");

    // PASSO 1 — carregar config
    let fabricantes = fabricantesConfig();

    // PASSO 2 — normalizar fabricante
    let fabricanteNome = dados.fabricante
        .toLowerCase()
        .trim();

    let fabricante = fabricantes[fabricanteNome];

    if (!fabricante) {

        alert("Fabricante não encontrado: " + dados.fabricante);

        return null;
    }

    // PASSO 3 — copiar template
    let mensagem = fabricante.template;

    // PASSO 4 — substituir placeholders

    mensagem = mensagem.replace("{{serial}}", dados.serial);

    mensagem = mensagem.replace("{{hostname}}", dados.hostname);

    mensagem = mensagem.replace("{{problema}}", dados.problema);

    mensagem = mensagem.replace("{{tecnico}}", dados.tecnico);

    console.log("Mensagem gerada:");
    console.log(mensagem);

    // PASSO 5 — retornar pacote completo

    return {

        email: fabricante.email,

        assunto: fabricante.assunto,

        corpo: mensagem

    };

}

/* Oque faz?
* Transforma "e-mail", "assunto" e "corpo" em "mailto:" e abre no Outlook
*/ 
function criarURLdoOutlook(emailData) {

    console.log("Criando URL do Outlook...");

    if (!emailData) {

        alert("Dados de e-mail inválidos.");

        return null;

    }

    // PASSO 1 — codificar conteúdo

    let destinatario = encodeURIComponent(emailData.email);

    let assunto = encodeURIComponent(emailData.assunto);

    let corpo = encodeURIComponent(emailData.corpo);

    // PASSO 2 — montar URL mailto

    let url =
        `mailto:${destinatario}` +
        `?subject=${assunto}` +
        `&body=${corpo}`;

    console.log("URL criada:");
    console.log(url);

    return url;

}

/* Oque faz?
* Abre a nova aba com o e-mail. Sem ela a URL abre, mas não direciona pro Outlook, fica na aba do Teams. Com ela, força abrir no Outlook.
*/ 
function abrirOutlook(url) {

    console.log("Abrindo Outlook...");

    if (!url) {

        alert("URL inválida.");

        return;

    }

    window.open(url, "_blank");

}

/* Oque faz?
* É o Orquestrador. Executa tudo na ordem certa. Se qualquer passo falhar, para. Evita erro em cascata.
*/ 
function executarFluxo() {

    console.log("=== INÍCIO DO FLUXO ===");

    // PASSO 1 — extrair dados

    let dados = extrairDadosTask();

    if (!dados) {

        console.log("Falha ao extrair dados.");
        return;

    }

    // PASSO 2 — validar dados

    let dadosValidos = validarDados(dados);

    if (!dadosValidos) {

        console.log("Dados inválidos.");
        return;

    }

    // PASSO 3 — gerar mensagem

    let emailData = gerarMensagem(dados);

    if (!emailData) {

        console.log("Erro ao gerar mensagem.");
        return;

    }

    // PASSO 4 — criar URL

    let url = criarURLdoOutlook(emailData);

    if (!url) {

        console.log("Erro ao criar URL.");
        return;

    }

    // PASSO 5 — abrir Outlook

    abrirOutlook(url);

    console.log("=== FIM DO FLUXO ===");

}

/* Oque faz?
* É quem ativa automação, disparando o executarFluxo(). Também é responsável por criar o botão na interface do Teams, para o usuário clicar e iniciar o processo. Deve ser executada assim que a página carregar, e também observar mudanças no DOM para garantir que o botão esteja sempre presente quando necessário.
*/ 
function criarBotaoUI() {

    console.log("Criando botão UI...");

    // Evitar criar botão duplicado
    if (document.getElementById("btn-automacao-email")) {

        console.log("Botão já existe.");
        return;

    }

    // PASSO 1 — criar botão

    let botao = document.createElement("button");

    botao.id = "btn-automacao-email";

    botao.innerText = "Enviar E-mail Garantia";

    // Estilo básico

    botao.style.marginLeft = "10px";

    botao.style.padding = "6px 10px";

    botao.style.backgroundColor = "#0078D4";

    botao.style.color = "white";

    botao.style.border = "none";

    botao.style.borderRadius = "4px";

    botao.style.cursor = "pointer";

    botao.style.fontSize = "12px";

    // PASSO 2 — ação do clique

    botao.addEventListener("click", function () {

        executarFluxo();

    });

    // PASSO 3 — encontrar local da Task

    let headerTask =
        document.querySelector('[data-testid="task-header"]') ||
        document.querySelector('[class*="header"]');

    if (!headerTask) {

        console.log("Header da task não encontrado.");

        return;

    }

    // PASSO 4 — inserir botão

    headerTask.appendChild(botao);

    console.log("Botão criado com sucesso.");

}

/* Oque faz?
* Por ter "MutationObserver", Observa quando a Task aparece. Isso é imprescindível pro botão SEMPRE aparecer.
*/ 
function esperarTaskAbrir() {

    console.log("Observando abertura de task...");

    const observer = new MutationObserver(() => {

        let taskAberta =
        //Tem que verificar se id da task é confiável.
            document.querySelector('[data-testid="task-header"]');

        if (taskAberta) {

            console.log("Task detectada.");

            criarBotaoUI();

        }

    });

    observer.observe(document.body, {

        childList: true,
        subtree: true

    });

}
