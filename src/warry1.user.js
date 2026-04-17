// Funções criadas: fabricantesConfig(), formatarFabricante() extrairDadosTask(), validarDados(), gerarMensagem(), criarURLOutlook(),abrirOutlook(), criarBotaoUI(), executarFluxo()

/** Considerações Iniciais:
 * Como o Teams é dinâmico (por ser Single Page Application) e carrega devagar, há a mudança de DOM. Verificar como tratar isto
 * Padronizar Formato da descrição na Task : Isso dá pra resolver com modelo de nota no GLPI.
 * Tratamento de múltiplos fabricantes (Sensitive Case, variações de nome, etc), com suporte a varições comuns
 * Logs para debug : Utilização logs, console.log para cada tratativa. 
*/ 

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


gerarMensagem()

criarURLOutlook()

abrirOutlook() 

criarBotaoUI()

executarFluxo()
