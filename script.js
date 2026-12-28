
"use strict";

// =====================================================
// PAINEL PCP - MULTIAÇOS
// TRÊS ARQUIVOS / SEM NODE.JS / SEM SERVIDOR LOCAL
// =====================================================

const CONFIG = {
    abasERP: [
        "Carga de Máquinas",
        "RELATORIO ERP"
    ],
    linhaMaximaCabecalhoOS: 20
};

let dadosProcessados = {
    ops: [],
    oss: [],
    ossPendentes: [],
    ossLancadas: [],
    atualizadoEm: null,
    arquivoERP: "",
    arquivoOS: "",
    arquivoRelatorioOS: "",
    dataSeparacao: null
};

// =====================================================
// INICIALIZAÇÃO
// =====================================================

document.addEventListener("DOMContentLoaded", () => {
    const botao = document.getElementById("btnImportarERP");
    const botaoExportar = document.getElementById("btnExportarExcel");

    if (botao) {
        botao.addEventListener("click", processarRelatorios);
    }

    if (botaoExportar) {
        botaoExportar.addEventListener("click", exportarRelatorioExcel);
        botaoExportar.disabled = true;
    }

    configurarBotaoEmail();
    configurarMenu();

    atualizarIndicadores();
    renderizarRelatorio();
    renderizarAcompanhamentoOS();
    renderizarGraficos();
});

// =====================================================
// MENU LATERAL
// CONTROLE ÚNICO DE CLIQUE E ROLAGEM
// =====================================================

function configurarMenu() {
    const links = Array.from(
        document.querySelectorAll(".menu-link")
    );

    const secoes = links
        .map(link => {
            const destino = link.getAttribute("href");

            if (!destino || !destino.startsWith("#")) {
                return null;
            }

            const secao = document.querySelector(destino);

            if (!secao) {
                return null;
            }

            return {
                link,
                secao
            };
        })
        .filter(Boolean);

    let agendado = false;

    function secaoEstaVisivel(secao) {
        if (!secao) {
            return false;
        }

        const estilo = window.getComputedStyle(secao);

        return (
            estilo.display !== "none" &&
            estilo.visibility !== "hidden" &&
            secao.getClientRects().length > 0
        );
    }

    function ativarMenu(linkAtivo) {
        links.forEach(link => {
            const ativo = link === linkAtivo;

            link.classList.toggle("ativo", ativo);

            if (ativo) {
                link.setAttribute("aria-current", "location");
            } else {
                link.removeAttribute("aria-current");
            }
        });
    }

    function verificarSecaoAtiva() {
        const secoesVisiveis = secoes.filter(item =>
            secaoEstaVisivel(item.secao)
        );

        if (secoesVisiveis.length === 0) {
            agendado = false;
            return;
        }

        const pontoReferencia = window.innerHeight * 0.35;

        let secaoAtiva = secoesVisiveis[0];

        secoesVisiveis.forEach(item => {
            const posicao = item.secao.getBoundingClientRect().top;

            if (posicao <= pontoReferencia) {
                secaoAtiva = item;
            }
        });

        const chegouAoFinal =
            window.innerHeight + window.scrollY >=
            document.documentElement.scrollHeight - 5;

        if (chegouAoFinal) {
            secaoAtiva = secoesVisiveis[
                secoesVisiveis.length - 1
            ];
        }

        ativarMenu(secaoAtiva.link);

        agendado = false;
    }

    function agendarVerificacao() {
        if (agendado) {
            return;
        }

        agendado = true;

        window.requestAnimationFrame(verificarSecaoAtiva);
    }

    links.forEach(item => {
        item.addEventListener("click", () => {
            if (!secaoEstaVisivel(item.secao)) {
                return;
            }

            ativarMenu(item.link);
        });
    });

    // Rolagem normal da janela
    window.addEventListener(
        "scroll",
        agendarVerificacao,
        { passive: true }
    );

    // Captura a rolagem de elementos internos
    document.addEventListener(
        "scroll",
        agendarVerificacao,
        {
            passive: true,
            capture: true
        }
    );

    window.addEventListener(
        "resize",
        agendarVerificacao
    );

    window.addEventListener(
        "hashchange",
        agendarVerificacao
    );

    const hashInicial = window.location.hash;

    if (hashInicial) {
        const itemInicial = secoes.find(
            item => item.secao.id === hashInicial.substring(1)
        );

        if (
            itemInicial &&
            secaoEstaVisivel(itemInicial.secao)
        ) {
            ativarMenu(itemInicial.link);
        }
    }

    agendarVerificacao();
}

// =====================================================
// PROCESSAMENTO PRINCIPAL
// =====================================================

async function processarRelatorios() {
    const arquivoERP = document.getElementById("arquivoERP")?.files?.[0];
    const arquivoOS = document.getElementById("arquivoOS")?.files?.[0];
    const arquivoRelatorioOS = document.getElementById("arquivoRelatorioOS")?.files?.[0];

    const resumo = document.getElementById("resumoImportacao");
    const botao = document.getElementById("btnImportarERP");

    try {
        if (!arquivoERP) {
            throw new Error("Selecione o arquivo do Relatório ERP.");
        }

        if (!arquivoOS) {
            throw new Error("Selecione o arquivo de OS / Separação.");
        }

        if (!arquivoRelatorioOS) {
            throw new Error("Selecione o Relatório de OS extraído do sistema.");
        }

        if (typeof XLSX === "undefined") {
            throw new Error(
                "A biblioteca XLSX não foi carregada. Verifique sua conexão com a internet."
            );
        }

        if (botao) {
            botao.disabled = true;
            botao.textContent = "Processando arquivos...";
        }

        definirTexto("mensagemImportacao", "Lendo os três arquivos selecionados...");
        definirTexto("resumoImportacao", "");

        const wbERP = await lerArquivoExcel(arquivoERP);
        const wbOS = await lerArquivoExcel(arquivoOS);
        const wbRelatorioOS = await lerArquivoExcel(arquivoRelatorioOS);

        const wsERP = localizarUmaDasAbas(
            wbERP,
            CONFIG.abasERP
        );

        if (!wsERP) {
            throw new Error(
                'Não encontrei a aba "Carga de Máquinas" ou "RELATORIO ERP" no arquivo ERP.'
            );
        }

        const hoje = dataSemHorario(new Date());
        const dataBuscaOS = ultimoDiaUtilAnterior(hoje);

        const nomeAbaOS = String(
            dataBuscaOS.getDate()
        ).padStart(2, "0");

        definirTexto(
            "mensagemImportacao",
            `Localizando a aba ${nomeAbaOS} do arquivo de Separação...`
        );

        const nomeAbaEncontrada = localizarAbaDiaria(
            wbOS,
            dataBuscaOS
        );

        if (!nomeAbaEncontrada) {
            throw new Error(
                `A aba "${nomeAbaOS}" não foi encontrada no arquivo selecionado. ` +
                `Data procurada: ${formatarData(dataBuscaOS)}. ` +
                `Confira se selecionou o arquivo do mês correto.`
            );
        }

        const wsSeparacao = wbOS.Sheets[nomeAbaEncontrada];

        definirTexto(
            "mensagemImportacao",
            "Processando Ordens de Produção..."
        );

        const ops = processarOPs(wsERP, hoje);

        definirTexto(
            "mensagemImportacao",
            "Lendo Ordens de Serviço da Separação..."
        );

        const oss = processarOSs(wsSeparacao);

        definirTexto(
            "mensagemImportacao",
            "Comparando as OSs com o relatório extraído do sistema..."
        );

        const numerosOSSistema = extrairOSsDoRelatorioSistema(
            wbRelatorioOS
        );

        const resultadoComparacao = compararOSs(
            oss,
            numerosOSSistema
        );

        dadosProcessados = {
            ops,
            oss: resultadoComparacao.todas,
            ossPendentes: resultadoComparacao.pendentes,
            ossLancadas: resultadoComparacao.lancadas,
            atualizadoEm: new Date(),
            arquivoERP: arquivoERP.name,
            arquivoOS: arquivoOS.name,
            arquivoRelatorioOS: arquivoRelatorioOS.name,
            dataSeparacao: dataBuscaOS
        };

        atualizarIndicadores();
        renderizarRelatorio();
        renderizarAcompanhamentoOS();
        renderizarGraficos();
        atualizarDataAtualizacao();

        const botaoExportar = document.getElementById("btnExportarExcel");

        if (botaoExportar) {
            botaoExportar.disabled = false;
        }

        const botaoEmail = document.getElementById("btnPrepararEmail");

        if (botaoEmail) {
            botaoEmail.disabled = false;
        }

        definirTexto("mensagemExportacao", "");
        definirTexto("mensagemEmail", "");

        const aguardandoOutros = ops.filter(
            op => op.prioridade === 35
        ).length;

        const qualidade = ops.filter(
            op => op.prioridade === 40
        ).length;

        const opsComDataVencida = ops.filter(
            op => op.prioridade >= 1 && op.prioridade <= 31
        ).length;

        definirTexto(
            "mensagemImportacao",
            "Relatórios processados com sucesso!"
        );

        if (resumo) {
            resumo.innerHTML = `
                <strong>Resumo da atualização</strong>

                <p>OPs com data de corte vencida: ${opsComDataVencida}</p>

                <p>OPs aguardando outros processos: ${aguardandoOutros}</p>

                <p>OPs em Qualidade: ${qualidade}</p>

                <p>OSs pendentes: ${resultadoComparacao.pendentes.length}</p>

                <p>Total de pendências: ${ops.length + resultadoComparacao.pendentes.length}</p>

                <p>
                    Aba de Separação consultada:
                    ${escaparHTML(nomeAbaEncontrada)}
                </p>

                <p>
                    Data de referência:
                    ${formatarData(dataBuscaOS)}
                </p>

                <p>
                    Arquivo ERP:
                    ${escaparHTML(arquivoERP.name)}
                </p>

                <p>
                    Arquivo Separação:
                    ${escaparHTML(arquivoOS.name)}
                </p>

                <p>
                    Relatório de OS:
                    ${escaparHTML(arquivoRelatorioOS.name)}
                </p>

                <p>
                    Atualizado em:
                    ${formatarDataHora(new Date())}
                </p>
            `;
        }

    } catch (erro) {
        console.error("Erro ao processar relatórios:", erro);

        definirTexto("mensagemImportacao", erro.message);

        definirTexto(
            "resumoImportacao",
            "A atualização não foi concluída. Confira os arquivos e as abas selecionadas."
        );

    } finally {
        if (botao) {
            botao.disabled = false;
            botao.textContent = "Atualizar Relatório";
        }
    }
}

// =====================================================
// LER ARQUIVO EXCEL
// =====================================================

async function lerArquivoExcel(arquivo) {
    const buffer = await arquivo.arrayBuffer();

    return XLSX.read(buffer, {
        type: "array",
        cellDates: true
    });
}

// =====================================================
// LOCALIZAR ABA
// =====================================================

function localizarAba(workbook, nomeProcurado) {
    const procurado = normalizarCabecalho(nomeProcurado);

    const nomeEncontrado = workbook.SheetNames.find(
        nome => normalizarCabecalho(nome) === procurado
    );

    return nomeEncontrado
        ? workbook.Sheets[nomeEncontrado]
        : null;
}

// =====================================================
// LOCALIZAR UMA DAS ABAS DO ERP
// =====================================================

function localizarUmaDasAbas(workbook, nomes) {
    for (const nome of nomes) {
        const aba = localizarAba(workbook, nome);

        if (aba) {
            return aba;
        }
    }

    return null;
}

// =====================================================
// LOCALIZAR ABA DIÁRIA
// =====================================================

function localizarAbaDiaria(workbook, data) {
    const dia = String(data.getDate()).padStart(2, "0");
    const mes = String(data.getMonth() + 1).padStart(2, "0");

    const alternativas = [
        dia,
        String(data.getDate()),
        `${dia}-${mes}`,
        `${dia}.${mes}`,
        `${dia}/${mes}`
    ];

    for (const alternativa of alternativas) {
        const encontrada = workbook.SheetNames.find(
            nome =>
                normalizarCabecalho(nome) ===
                normalizarCabecalho(alternativa)
        );

        if (encontrada) {
            return encontrada;
        }
    }

    return null;
}

// =====================================================
// CONVERTER ABA EM MATRIZ
// =====================================================

function planilhaEmMatriz(aba) {
    return XLSX.utils.sheet_to_json(aba, {
        header: 1,
        defval: "",
        raw: true
    });
}

// =====================================================
// PROCESSAR OPs
// REGRAS DA MACRO CORAÇÃO
// =====================================================

function processarOPs(aba, hoje) {
    const linhas = planilhaEmMatriz(aba);
    const ops = [];
    const diaAtual = hoje.getDate();

    /*
        COLUNAS DO ERP:

        A = Recurso
        B = Ordem de Produção
        F = Prioridade
        G = Status (não utilizado como prioridade)
        H = 1ª Data Entrega
        I = Cliente

        REGRAS:

        1 a 31 = Dia de corte
        33 = Ignorar
        35 = Aguardando outros processos
        40 = Qualidade
        Demais valores = Ignorar
    */

    for (let i = 1; i < linhas.length; i++) {
        const linha = linhas[i];

        const recurso = linha[0];
        const ordem = linha[1];
        const prioridadeOriginal = linha[5];
        const primeiraEntrega = linha[7];
        const cliente = linha[8];

        const numero = String(ordem ?? "").trim();

        if (!numero) {
            continue;
        }

        const prioridade = converterNumero(prioridadeOriginal);

        if (
            prioridade === null ||
            !Number.isInteger(prioridade)
        ) {
            continue;
        }

        if (prioridade === 33) {
            continue;
        }

        const dataEntrega = converterData(primeiraEntrega);

        const dadosOP = {
            numero,
            cliente: String(cliente ?? "").trim(),
            recurso: String(recurso ?? "").trim(),
            dataCorte: null,
            dias: null,
            dataEntrega,
            prioridade,
            tipo: "OP"
        };

        if (prioridade === 35) {
            ops.push({
                ...dadosOP,
                classificacao: "Aguardando outros processos"
            });

            continue;
        }

        if (prioridade === 40) {
            ops.push({
                ...dadosOP,
                classificacao: "Qualidade"
            });

            continue;
        }

        if (prioridade < 1 || prioridade > 31) {
            continue;
        }

        let anoCorte = hoje.getFullYear();
        let mesCorte = hoje.getMonth();

        if (prioridade > diaAtual) {
            mesCorte--;
        }

        const ultimoDiaMes = new Date(
            anoCorte,
            mesCorte + 1,
            0
        ).getDate();

        const diaCorte = Math.min(
            prioridade,
            ultimoDiaMes
        );

        const dataCorte = new Date(
            anoCorte,
            mesCorte,
            diaCorte
        );

        if (dataCorte.getTime() >= hoje.getTime()) {
            continue;
        }

        const dias = Math.round(
            (hoje.getTime() - dataCorte.getTime()) /
            86400000
        );

        ops.push({
            ...dadosOP,
            dataCorte,
            dias,
            classificacao: "Data de corte"
        });
    }

    ops.sort((a, b) => {
        if (a.dataCorte && !b.dataCorte) {
            return -1;
        }

        if (!a.dataCorte && b.dataCorte) {
            return 1;
        }

        if (a.dataCorte && b.dataCorte) {
            const diferenca = a.dataCorte - b.dataCorte;

            if (diferenca !== 0) {
                return diferenca;
            }
        }

        return compararDatas(
            a.dataEntrega,
            b.dataEntrega
        );
    });

    return ops;
}

// =====================================================
// PROCESSAR OSs DA SEPARAÇÃO
// UTILIZA SOMENTE O.S. E CLIENTE
// =====================================================

function processarOSs(aba) {
    const linhas = planilhaEmMatriz(aba);
    const oss = [];
    const osAdicionadas = new Set();

    const estrutura = localizarCabecalhosOS(linhas);

    if (!estrutura) {
        throw new Error(
            'Não encontrei os cabeçalhos "O.S." e "Cliente" na aba diária de Separação.'
        );
    }

    const {
        linhaCabecalho,
        colunaOS,
        colunaCliente
    } = estrutura;

    for (
        let i = linhaCabecalho + 1;
        i < linhas.length;
        i++
    ) {
        const linha = linhas[i];

        const numeroOriginal = String(
            linha[colunaOS] ?? ""
        ).trim();

        const cliente = String(
            linha[colunaCliente] ?? ""
        ).trim();

        if (!numeroOriginal || !cliente) {
            continue;
        }

        const numero = normalizarOS(numeroOriginal);

        if (!numero || osAdicionadas.has(numero)) {
            continue;
        }

        oss.push({
            numero,
            cliente,
            recurso: "",
            dataCorte: null,
            dias: null,
            dataEntrega: null,
            tipo: "OS",
            situacao: ""
        });

        osAdicionadas.add(numero);
    }

    return oss;
}

// =====================================================
// LOCALIZAR CABEÇALHOS DA SEPARAÇÃO
// =====================================================

function localizarCabecalhosOS(linhas) {
    for (
        let i = 0;
        i < Math.min(
            linhas.length,
            CONFIG.linhaMaximaCabecalhoOS
        );
        i++
    ) {
        const cabecalho = linhas[i];

        let colunaOS = -1;
        let colunaCliente = -1;

        for (let j = 0; j < cabecalho.length; j++) {
            const nome = normalizarCabecalho(cabecalho[j]);

            if ([
                "OS",
                "NUMEROOS",
                "NUMERODAOS",
                "ORDEMDESERVICO"
            ].includes(nome)) {
                colunaOS = j;
            }

            if ([
                "CLIENTE",
                "NOMECLIENTE"
            ].includes(nome)) {
                colunaCliente = j;
            }
        }

        if (colunaOS !== -1 && colunaCliente !== -1) {
            return {
                linhaCabecalho: i,
                colunaOS,
                colunaCliente
            };
        }
    }

    return null;
}

// =====================================================
// EXTRAIR OSs DO RELATÓRIO DO SISTEMA
// =====================================================

function extrairOSsDoRelatorioSistema(workbook) {
    for (const nomeAba of workbook.SheetNames) {
        const aba = workbook.Sheets[nomeAba];
        const linhas = planilhaEmMatriz(aba);

        const estrutura = localizarCabecalhoRelatorioOS(linhas);

        if (!estrutura) {
            continue;
        }

        const numeros = new Set();

        for (
            let i = estrutura.linhaCabecalho + 1;
            i < linhas.length;
            i++
        ) {
            const valor = linhas[i][0];

            if (
                valor === null ||
                valor === undefined ||
                String(valor).trim() === ""
            ) {
                continue;
            }

            const numero = normalizarOS(valor);

            if (numero) {
                numeros.add(numero);
            }
        }

        if (numeros.size > 0) {
            return numeros;
        }
    }

    throw new Error(
        'Não encontrei OSs no Relatório de OS. Confira se a coluna A contém o cabeçalho "O.S." e se o arquivo correto foi selecionado.'
    );
}

// =====================================================
// LOCALIZAR CABEÇALHO DO RELATÓRIO DE OS
// =====================================================

function localizarCabecalhoRelatorioOS(linhas) {
    const limite = Math.min(linhas.length, 30);

    for (let i = 0; i < limite; i++) {
        const colunaA = normalizarCabecalho(linhas[i][0]);
        const colunaC = normalizarCabecalho(linhas[i][2]);

        const cabecalhoOS = [
            "OS",
            "NUMEROOS",
            "NUMERODAOS",
            "ORDEMDESERVICO"
        ].includes(colunaA);

        const cabecalhoCliente = [
            "CLIENTE",
            "NOMECLIENTE"
        ].includes(colunaC);

        if (cabecalhoOS && cabecalhoCliente) {
            return {
                linhaCabecalho: i
            };
        }
    }

    return null;
}

// =====================================================
// COMPARAR OSs
// =====================================================

function compararOSs(ossSeparacao, numerosOSSistema) {
    const todas = [];
    const pendentes = [];
    const lancadas = [];

    for (const os of ossSeparacao) {
        const estaNoSistema = numerosOSSistema.has(
            normalizarOS(os.numero)
        );

        const registro = {
            ...os,
            situacao: estaNoSistema
                ? "Pendente"
                : "Já lançada"
        };

        todas.push(registro);

        if (estaNoSistema) {
            pendentes.push(registro);
        } else {
            lancadas.push(registro);
        }
    }

    return {
        todas,
        pendentes,
        lancadas
    };
}

// =====================================================
// NORMALIZAR NÚMERO DA OS
// =====================================================

function normalizarOS(valor) {
    return String(valor ?? "")
        .replace(/\u00A0/g, " ")
        .replace(/\t/g, "")
        .trim()
        .split("/")[0]
        .trim();
}

// =====================================================
// NORMALIZAR CABEÇALHOS
// =====================================================

function normalizarCabecalho(valor) {
    return String(valor ?? "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/\u00A0/g, " ")
        .replace(/[.]/g, "")
        .replace(/\s+/g, "")
        .replace(/[_-]/g, "")
        .trim()
        .toUpperCase();
}

// =====================================================
// ÚLTIMO DIA ÚTIL ANTERIOR
// SÁBADOS E DOMINGOS
// =====================================================

function ultimoDiaUtilAnterior(data) {
    const resultado = dataSemHorario(data);

    resultado.setDate(resultado.getDate() - 1);

    while (
        resultado.getDay() === 0 ||
        resultado.getDay() === 6
    ) {
        resultado.setDate(resultado.getDate() - 1);
    }

    return resultado;
}

// =====================================================
// ATUALIZAR INDICADORES
// =====================================================

function atualizarIndicadores() {
    const totalOP = dadosProcessados.ops.length;
    const totalOS = dadosProcessados.ossPendentes.length;
    const totalPendencias = totalOP + totalOS;

    definirTexto("totalOP", totalOP);
    definirTexto("totalOS", totalOS);
    definirTexto("totalPendencias", totalPendencias);

    definirTexto(
        "total-registros",
        `${totalPendencias} registros`
    );

    definirTexto(
        "resumo-pendencias",
        `Pendências: ${totalOP} OP's + ${totalOS} OS`
    );

    definirTexto(
        "total-os-pendentes",
        `${totalOS} OSs pendentes`
    );
}

// =====================================================
// DEFINIR TEXTO
// =====================================================

function definirTexto(id, valor) {
    const elemento = document.getElementById(id);

    if (elemento) {
        elemento.textContent = valor;
    }
}

// =====================================================
// RENDERIZAR RELATÓRIO PRINCIPAL
// =====================================================

function renderizarRelatorio() {
    const corpo = document.getElementById("corpo-relatorio");

    if (!corpo) {
        return;
    }

    corpo.replaceChildren();

    const registros = [
        ...dadosProcessados.ops,
        ...dadosProcessados.ossPendentes
    ];

    if (registros.length === 0) {
        adicionarLinhaVazia(
            corpo,
            "Nenhuma pendência encontrada."
        );

        return;
    }

    registros.forEach((registro, indice) => {
        const linha = document.createElement("tr");

        let valorDataCorte = formatarDataCurta(
            registro.dataCorte
        );

        if (
            registro.prioridade === 35 ||
            registro.prioridade === 40
        ) {
            valorDataCorte = registro.classificacao;
        }

        const valores = [
            indice + 1,
            registro.cliente,
            registro.numero,
            registro.recurso || "",
            valorDataCorte,
            registro.dias ?? "",
            formatarData(registro.dataEntrega)
        ];

        valores.forEach(valor => {
            const celula = document.createElement("td");
            celula.textContent = valor ?? "";
            linha.appendChild(celula);
        });

        linha.dataset.tipo = registro.tipo;

        if (registro.prioridade === 35) {
            linha.dataset.prioridade = "35";
            linha.classList.add("op-outros-processos");
        }

        if (registro.prioridade === 40) {
            linha.dataset.prioridade = "40";
            linha.classList.add("op-qualidade");
        }

        corpo.appendChild(linha);
    });
}

// =====================================================
// CONFIGURAR BOTÃO PARA PREPARAR E-MAIL
// =====================================================

function configurarBotaoEmail() {
    const botaoExcel = document.getElementById("btnExportarExcel");

    if (!botaoExcel || document.getElementById("btnPrepararEmail")) {
        return;
    }

    const botaoEmail = document.createElement("button");
    botaoEmail.type = "button";
    botaoEmail.id = "btnPrepararEmail";
    botaoEmail.className = botaoExcel.className || "btn-primary";
    botaoEmail.textContent = "Preparar e-mail do relatório";
    botaoEmail.disabled = true;
    botaoEmail.style.marginTop = "10px";
    botaoEmail.addEventListener("click", prepararEmailRelatorio);

    const mensagem = document.createElement("div");
    mensagem.id = "mensagemEmail";
    mensagem.className = "import-message";
    mensagem.setAttribute("role", "status");

    botaoExcel.insertAdjacentElement("afterend", botaoEmail);
    botaoEmail.insertAdjacentElement("afterend", mensagem);
}

// =====================================================
// PREPARAR E-MAIL DO RELATÓRIO
// GERA UM ARQUIVO .EML PARA ABRIR NO OUTLOOK
// =====================================================

function prepararEmailRelatorio() {
    const botao = document.getElementById("btnPrepararEmail");

    const destinatariosPara = [
        'Estela Martins <Estela.martins@multiacos.com>',
        'Robson Costa <Robson.costa@multiacos.com>',
        'Everaldo Orlandin <Everaldo.orlandin@multiacos.com>',
        'Ricardo Ferreira <Ricardo.ferreira@multiacos.com>',
        'Willians Bispo <Willians.bispo@multiacos.com>',
        'Ronaldo Barros <Ronaldo.barros@multiacos.com>'
    ];

    const destinatariosCc = [
        'Raissa Victorio <Raissa.victorio@multiacos.com>',
        'Rafaella Pieroni <rafaella.pieroni@multiacos.com>'
    ];

    try {
        if (!dadosProcessados.atualizadoEm) {
            throw new Error("Atualize os três relatórios antes de preparar o e-mail.");
        }

        if (botao) {
            botao.disabled = true;
            botao.textContent = "Preparando e-mail...";
        }

        const registros = [
            ...dadosProcessados.ops,
            ...dadosProcessados.ossPendentes
        ];

        const totalOP = dadosProcessados.ops.length;
        const totalOS = dadosProcessados.ossPendentes.length;
        const totalPendencias = totalOP + totalOS;
        const agora = dadosProcessados.atualizadoEm;

        const dataAssunto = [
            String(agora.getDate()).padStart(2, "0"),
            String(agora.getMonth() + 1).padStart(2, "0"),
            String(agora.getFullYear()).slice(-2)
        ].join(".");

        const assunto = `RELATÓRIO DE PENDÊNCIAS - ${dataAssunto}`;
        const titulo = "RELATÓRIO DE OPs e OS's";

        const linhasTabela = registros.length
            ? registros.map((registro, indice) => {
                let dataCorteOuClassificacao = formatarDataCurta(registro.dataCorte);

                if (registro.prioridade === 35 || registro.prioridade === 40) {
                    dataCorteOuClassificacao = registro.classificacao || "";
                }

                const valores = [
                    indice + 1,
                    registro.cliente || "",
                    registro.numero || "",
                    registro.recurso || "",
                    dataCorteOuClassificacao,
                    registro.dias ?? "",
                    formatarData(registro.dataEntrega)
                ];

                return `<tr>${valores.map(valor =>
                    `<td style="border:1px solid #d7e0e8;padding:8px 9px;text-align:left;vertical-align:top;">${escaparHTML(valor)}</td>`
                ).join("")}</tr>`;
            }).join("")
            : '<tr><td colspan="7" style="border:1px solid #d7e0e8;padding:12px;text-align:center;">Nenhuma pendência encontrada.</td></tr>';

        const html = `
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${escaparHTML(titulo)}</title>
</head>
<body style="margin:0;padding:24px;background:#f3f6f9;font-family:Arial,Helvetica,sans-serif;color:#243447;">
    <div style="max-width:1100px;margin:0 auto;background:#ffffff;border:1px solid #dce4ec;border-radius:8px;overflow:hidden;">
        <div style="padding:22px 24px;background:#1f4e79;color:#ffffff;">
            <h1 style="margin:0;font-size:22px;line-height:1.3;">${escaparHTML(titulo)}</h1>
            <p style="margin:8px 0 0;font-size:13px;color:#eaf2f8;">ATUALIZADO EM ${escaparHTML(formatarDataHora(agora))}</p>
        </div>
        <div style="padding:20px 24px;">
            <p style="margin:0 0 16px;">Prezados, bom dia.<br>Segue o relatório de pendências das OP’s e OS’s como solicitado.</p>
            <table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:separate;border-spacing:8px 0;margin:0 0 20px;">
                <tr>
                    <td style="width:33%;padding:12px;background:#edf3f8;border-radius:5px;"><div style="font-size:12px;color:#526779;">OPs pendentes</div><strong style="display:block;margin-top:4px;font-size:22px;color:#1f4e79;">${totalOP}</strong></td>
                    <td style="width:33%;padding:12px;background:#edf3f8;border-radius:5px;"><div style="font-size:12px;color:#526779;">OSs pendentes</div><strong style="display:block;margin-top:4px;font-size:22px;color:#1f4e79;">${totalOS}</strong></td>
                    <td style="width:33%;padding:12px;background:#edf3f8;border-radius:5px;"><div style="font-size:12px;color:#526779;">Total de pendências</div><strong style="display:block;margin-top:4px;font-size:22px;color:#1f4e79;">${totalPendencias}</strong></td>
                </tr>
            </table>
            <div style="overflow-x:auto;">
                <table cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;font-size:12px;">
                    <thead>
                        <tr style="background:#1f4e79;color:#ffffff;">
                            ${["Nº", "Cliente 1ª Data Entrega", "OP's e OS's", "Recurso", "Data de Corte e Separação", "Dias", "1ª Data Entrega"].map(t => `<th style="border:1px solid #1f4e79;padding:10px 8px;text-align:left;white-space:nowrap;">${escaparHTML(t)}</th>`).join("")}
                        </tr>
                    </thead>
                    <tbody>${linhasTabela}</tbody>
                </table>
            </div>
            <p style="margin:18px 0 0;font-size:11px;color:#687887;">Relatório gerado automaticamente pelo Painel PCP | Multiaços.</p>
        </div>
    </div>
</body>
</html>`;

        const textoPlano = [
            "Prezados, bom dia.",
            "Segue o relatório de pendências das OP’s e OS’s como solicitado.",
            "",
            `${titulo}`,
            `Atualizado em: ${formatarDataHora(agora)}`,
            `Pendências: ${totalOP} OP's + ${totalOS} OS | Total: ${totalPendencias}`,
            "",
            "Nº | Cliente 1ª Data Entrega | OP's e OS's | Recurso | Data de Corte e Separação | Dias | 1ª Data Entrega",
            ...registros.map((registro, indice) => {
                let corte = formatarDataCurta(registro.dataCorte);

                if (registro.prioridade === 35 || registro.prioridade === 40) {
                    corte = registro.classificacao || "";
                }

                return [
                    indice + 1,
                    registro.cliente || "",
                    registro.numero || "",
                    registro.recurso || "",
                    corte,
                    registro.dias ?? "",
                    formatarData(registro.dataEntrega)
                ].join(" | ");
            })
        ].join("\r\n");

        const limite = "----=_PainelPCP_" + Date.now().toString(36);

        const eml = [
            `To: ${destinatariosPara.join(", ")}`,
            `Cc: ${destinatariosCc.join(", ")}`,
            `Subject: ${assunto}`,
            "X-Unsent: 1",
            "MIME-Version: 1.0",
            `Content-Type: multipart/alternative; boundary="${limite}"`,
            "",
            `--${limite}`,
            "Content-Type: text/plain; charset=UTF-8",
            "Content-Transfer-Encoding: base64",
            "",
            codificarBase64UTF8(textoPlano),
            `--${limite}`,
            "Content-Type: text/html; charset=UTF-8",
            "Content-Transfer-Encoding: base64",
            "",
            codificarBase64UTF8(html),
            `--${limite}--`,
            ""
        ].join("\r\n");

        const arquivo = new Blob([eml], {
            type: "message/rfc822;charset=utf-8"
        });

        const url = URL.createObjectURL(arquivo);
        const link = document.createElement("a");

        const nomeArquivo = `Relatorio_PCP_${agora.getFullYear()}_${String(agora.getMonth() + 1).padStart(2, "0")}_${String(agora.getDate()).padStart(2, "0")}.eml`;

        link.href = url;
        link.download = nomeArquivo;
        document.body.appendChild(link);
        link.click();
        link.remove();
        URL.revokeObjectURL(url);

        definirTexto(
            "mensagemEmail",
            `Arquivo ${nomeArquivo} gerado com ${totalPendencias} pendência(s). Abra o arquivo no Outlook, confira os destinatários e o conteúdo e clique em Enviar.`
        );

    } catch (erro) {
        console.error("Erro ao preparar e-mail:", erro);
        definirTexto("mensagemEmail", erro.message || "Não foi possível preparar o e-mail.");

    } finally {
        if (botao) {
            botao.disabled = !dadosProcessados.atualizadoEm;
            botao.textContent = "Preparar e-mail do relatório";
        }
    }
}

// =====================================================
// CODIFICAR TEXTO UTF-8 EM BASE64
// =====================================================

function codificarBase64UTF8(texto) {
    const bytes = new TextEncoder().encode(String(texto ?? ""));
    let binario = "";
    const tamanhoBloco = 0x8000;

    for (let i = 0; i < bytes.length; i += tamanhoBloco) {
        binario += String.fromCharCode(...bytes.subarray(i, i + tamanhoBloco));
    }

    const base64 = btoa(binario);
    return base64.match(/.{1,76}/g)?.join("\r\n") || "";
}

// =====================================================
// EXPORTAR RELATÓRIO PRINCIPAL PARA EXCEL
// =====================================================

function exportarRelatorioExcel() {
    const botao = document.getElementById("btnExportarExcel");

    try {
        if (!dadosProcessados.atualizadoEm) {
            throw new Error("Atualize os três relatórios antes de gerar o Excel.");
        }

        if (typeof XLSX === "undefined") {
            throw new Error("A biblioteca Excel não foi carregada. Verifique a conexão com a internet.");
        }

        if (botao) {
            botao.disabled = true;
            botao.textContent = "Gerando Excel...";
        }

        const registros = [
            ...dadosProcessados.ops,
            ...dadosProcessados.ossPendentes
        ];

        const totalOP = dadosProcessados.ops.length;
        const totalOS = dadosProcessados.ossPendentes.length;
        const totalPendencias = totalOP + totalOS;

        const linhas = [
            ["RELATÓRIO DE OPs e OS's"],
            [`ATUALIZADO EM ${formatarDataHora(dadosProcessados.atualizadoEm)}`],
            [`Pendências: ${totalOP} OP's + ${totalOS} OS | Total: ${totalPendencias}`],
            [
                "Nº",
                "Cliente 1ª Data Entrega",
                "OP's e OS's",
                "Recurso",
                "Data de Corte e Separação",
                "Dias",
                "1ª Data Entrega"
            ]
        ];

        registros.forEach((registro, indice) => {
            let dataCorteOuClassificacao = registro.dataCorte || "";

            if (registro.prioridade === 35 || registro.prioridade === 40) {
                dataCorteOuClassificacao = registro.classificacao || "";
            }

            linhas.push([
                indice + 1,
                registro.cliente || "",
                registro.numero || "",
                registro.recurso || "",
                dataCorteOuClassificacao,
                registro.dias ?? "",
                registro.dataEntrega || ""
            ]);
        });

        if (registros.length === 0) {
            linhas.push(["", "Nenhuma pendência encontrada.", "", "", "", "", ""]);
        }

        const planilha = XLSX.utils.aoa_to_sheet(linhas);

        planilha["!merges"] = [
            { s: { r: 0, c: 0 }, e: { r: 0, c: 6 } },
            { s: { r: 1, c: 0 }, e: { r: 1, c: 6 } },
            { s: { r: 2, c: 0 }, e: { r: 2, c: 6 } }
        ];

        planilha["!cols"] = [
            { wch: 8 },
            { wch: 34 },
            { wch: 18 },
            { wch: 18 },
            { wch: 29 },
            { wch: 10 },
            { wch: 20 }
        ];

        const ultimaLinha = Math.max(4, linhas.length);

        planilha["!autofilter"] = {
            ref: `A4:G${ultimaLinha}`
        };

        for (let linha = 5; linha <= ultimaLinha; linha++) {
            const celulaCorte = planilha[`E${linha}`];
            const celulaEntrega = planilha[`G${linha}`];

            if (celulaCorte && celulaCorte.v instanceof Date) {
                celulaCorte.z = "dd/mm/yyyy";
            }

            if (celulaEntrega && celulaEntrega.v instanceof Date) {
                celulaEntrega.z = "dd/mm/yyyy";
            }
        }

        const workbook = XLSX.utils.book_new();

        XLSX.utils.book_append_sheet(
            workbook,
            planilha,
            "Relatório PCP"
        );

        workbook.Props = {
            Title: "Relatório de Pendências PCP - Multiaços",
            Subject: "Relatório de OPs e OSs pendentes",
            Author: "Painel PCP - Multiaços",
            CreatedDate: new Date()
        };

        const agora = new Date();

        const nomeArquivo = [
            "Relatorio_PCP",
            agora.getFullYear(),
            String(agora.getMonth() + 1).padStart(2, "0"),
            String(agora.getDate()).padStart(2, "0")
        ].join("_") + ".xlsx";

        XLSX.writeFile(workbook, nomeArquivo, {
            bookType: "xlsx",
            compression: true
        });

        definirTexto(
            "mensagemExportacao",
            `Excel gerado: ${nomeArquivo}. O arquivo contém ${totalPendencias} pendência(s), conforme o relatório exibido no painel.`
        );

    } catch (erro) {
        console.error("Erro ao gerar relatório Excel:", erro);

        definirTexto(
            "mensagemExportacao",
            erro.message || "Não foi possível gerar o Excel."
        );

    } finally {
        if (botao) {
            botao.disabled = !dadosProcessados.atualizadoEm;
            botao.textContent = "Gerar relatório Excel";
        }
    }
}

// =====================================================
// RENDERIZAR ACOMPANHAMENTO DE OS
// MOSTRA SOMENTE AS OSs PENDENTES
// SEÇÃO SEMPRE VISÍVEL
// =====================================================

function renderizarAcompanhamentoOS() {
    const secao = document.getElementById("acompanhamento-os");
    const corpo = document.getElementById("corpo-acompanhamento-os");

    if (!secao || !corpo) {
        return;
    }

    // IMPORTANTE:
    // A seção não será mais escondida quando estiver vazia.
    // Isso permite que o menu navegue até ela normalmente.
    secao.style.display = "";

    corpo.replaceChildren();

    const ossPendentes = dadosProcessados.ossPendentes || [];

    if (ossPendentes.length === 0) {
        adicionarLinhaVaziaComColspan(
            corpo,
            dadosProcessados.atualizadoEm
                ? "Nenhuma OS pendente encontrada."
                : "Importe os relatórios para visualizar o acompanhamento de OS.",
            3
        );

        definirTexto(
            "total-os-pendentes",
            "0 OSs pendentes"
        );

        return;
    }

    ossPendentes.forEach((os, indice) => {
        const linha = document.createElement("tr");

        const valores = [
            indice + 1,
            os.numero,
            os.cliente
        ];

        valores.forEach(valor => {
            const celula = document.createElement("td");
            celula.textContent = valor ?? "";
            linha.appendChild(celula);
        });

        linha.dataset.tipo = "OS";

        corpo.appendChild(linha);
    });

    definirTexto(
        "total-os-pendentes",
        `${ossPendentes.length} OSs pendentes`
    );
}

// =====================================================
// ADICIONAR LINHA VAZIA - RELATÓRIO PRINCIPAL
// =====================================================

function adicionarLinhaVazia(corpo, mensagem) {
    adicionarLinhaVaziaComColspan(corpo, mensagem, 7);
}

// =====================================================
// ADICIONAR LINHA VAZIA COM COLSPAN
// =====================================================

function adicionarLinhaVaziaComColspan(
    corpo,
    mensagem,
    quantidadeColunas
) {
    const linha = document.createElement("tr");
    const celula = document.createElement("td");

    celula.colSpan = quantidadeColunas;
    celula.className = "empty-state";
    celula.textContent = mensagem;

    linha.appendChild(celula);
    corpo.appendChild(linha);
}

// =====================================================
// ATUALIZAR DATA DA IMPORTAÇÃO
// =====================================================

function atualizarDataAtualizacao() {
    const data = dadosProcessados.atualizadoEm;

    if (!data) {
        return;
    }

    definirTexto(
        "ultima-atualizacao",
        formatarDataHora(data)
    );

    definirTexto(
        "data-relatorio",
        `ATUALIZADO EM ${formatarData(data)} ÀS ${formatarHora(data)}`
    );
}

// =====================================================
// CONVERTER NÚMEROS
// =====================================================

function converterNumero(valor) {
    if (
        valor === "" ||
        valor === null ||
        valor === undefined
    ) {
        return null;
    }

    if (typeof valor === "number") {
        return Number.isFinite(valor) ? valor : null;
    }

    const texto = String(valor)
        .trim()
        .replace(",", ".");

    if (!texto) {
        return null;
    }

    const numero = Number(texto);

    return Number.isFinite(numero) ? numero : null;
}

// =====================================================
// CONVERTER DATAS
// =====================================================

function converterData(valor) {
    if (
        valor === "" ||
        valor === null ||
        valor === undefined
    ) {
        return null;
    }

    if (
        valor instanceof Date &&
        !isNaN(valor.getTime())
    ) {
        return dataSemHorario(valor);
    }

    if (typeof valor === "number") {
        const partes = XLSX.SSF.parse_date_code(valor);

        if (partes) {
            return criarDataValidada(
                partes.y,
                partes.m,
                partes.d
            );
        }

        return null;
    }

    const texto = String(valor).trim();

    const brasileira = texto.match(
        /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/
    );

    if (brasileira) {
        return criarDataValidada(
            Number(brasileira[3]),
            Number(brasileira[2]),
            Number(brasileira[1])
        );
    }

    const iso = texto.match(
        /^(\d{4})-(\d{2})-(\d{2})$/
    );

    if (iso) {
        return criarDataValidada(
            Number(iso[1]),
            Number(iso[2]),
            Number(iso[3])
        );
    }

    const tentativa = new Date(texto);

    if (!isNaN(tentativa.getTime())) {
        return dataSemHorario(tentativa);
    }

    return null;
}

// =====================================================
// CRIAR DATA VALIDADA
// =====================================================

function criarDataValidada(ano, mes, dia) {
    const data = new Date(
        ano,
        mes - 1,
        dia
    );

    if (
        data.getFullYear() !== ano ||
        data.getMonth() !== mes - 1 ||
        data.getDate() !== dia
    ) {
        return null;
    }

    return data;
}

// =====================================================
// REMOVER HORÁRIO
// =====================================================

function dataSemHorario(data) {
    return new Date(
        data.getFullYear(),
        data.getMonth(),
        data.getDate()
    );
}

// =====================================================
// COMPARAR DATAS
// =====================================================

function compararDatas(a, b) {
    if (!a && !b) return 0;
    if (!a) return 1;
    if (!b) return -1;

    return a.getTime() - b.getTime();
}

// =====================================================
// FORMATAR DATA COMPLETA
// =====================================================

function formatarData(data) {
    if (!data) return "";

    const d = converterData(data);

    if (!d) return "";

    return [
        String(d.getDate()).padStart(2, "0"),
        String(d.getMonth() + 1).padStart(2, "0"),
        d.getFullYear()
    ].join("/");
}

// =====================================================
// FORMATAR DATA CURTA
// =====================================================

function formatarDataCurta(data) {
    if (!data) return "";

    const d = converterData(data);

    if (!d) return "";

    return [
        String(d.getDate()).padStart(2, "0"),
        String(d.getMonth() + 1).padStart(2, "0")
    ].join("/");
}

// =====================================================
// FORMATAR HORA
// =====================================================

function formatarHora(data) {
    return (
        String(data.getHours()).padStart(2, "0") +
        ":" +
        String(data.getMinutes()).padStart(2, "0")
    );
}

// =====================================================
// FORMATAR DATA E HORA
// =====================================================

function formatarDataHora(data) {
    return `${formatarData(data)} às ${formatarHora(data)}`;
}

// =====================================================
// PROTEGER TEXTO EXIBIDO NO RESUMO
// =====================================================

function escaparHTML(valor) {
    return String(valor ?? "").replace(
        /[&<>"']/g,
        caractere => ({
            "&": "&amp;",
            "<": "&lt;",
            ">": "&gt;",
            '"': "&quot;",
            "'": "&#39;"
        })[caractere]
    );
}

// =====================================================
// GRÁFICOS DO PCP CONTROL CENTER
// DADOS REAIS DOS RELATÓRIOS IMPORTADOS
// =====================================================

function renderizarGraficos() {
    const painel = document.getElementById("painel-graficos-pcp");

    if (!painel) {
        return;
    }

    painel.replaceChildren();

    const ops = dadosProcessados.ops || [];
    const oss = dadosProcessados.ossPendentes || [];

    if (!dadosProcessados.atualizadoEm) {
        const vazio = document.createElement("div");
        vazio.className = "grafico-card largo";

        const mensagem = document.createElement("div");
        mensagem.className = "grafico-vazio";
        mensagem.textContent =
            "Importe os três relatórios para visualizar os indicadores gráficos do PCP.";

        vazio.appendChild(mensagem);
        painel.appendChild(vazio);
        return;
    }

    renderizarGraficoComparativo(painel, ops, oss);
    renderizarGraficoRecursos(painel, ops);
    renderizarGraficoClassificacao(painel, ops);
}

// =====================================================
// GRÁFICO 1 - OPs X OSs PENDENTES
// =====================================================

function renderizarGraficoComparativo(painel, ops, oss) {
    const totalOP = ops.length;
    const totalOS = oss.length;
    const total = totalOP + totalOS;

    const card = criarCardGrafico(
        "OPs x OSs pendentes",
        "Distribuição das pendências identificadas"
    );

    const conteudo = document.createElement("div");
    conteudo.className = "grafico-conteudo";

    if (total === 0) {
        conteudo.appendChild(criarMensagemGrafico(
            "Nenhuma pendência encontrada nos relatórios."
        ));
        card.appendChild(conteudo);
        painel.appendChild(card);
        return;
    }

    const percentualOP = (totalOP / total) * 100;
    const percentualOS = (totalOS / total) * 100;

    const donut = document.createElement("div");
    donut.className = "grafico-donut";

    donut.style.background = totalOP > 0 && totalOS > 0
        ? `conic-gradient(
            #00e58b 0% ${percentualOP}%,
            #28b8ff ${percentualOP}% 100%
        )`
        : totalOP > 0
            ? "conic-gradient(#00e58b 0% 100%)"
            : "conic-gradient(#28b8ff 0% 100%)";

    const centro = document.createElement("div");
    centro.className = "grafico-donut-centro";

    const numero = document.createElement("strong");
    numero.textContent = total;

    const legendaCentro = document.createElement("span");
    legendaCentro.textContent = "Pendências";

    centro.append(numero, legendaCentro);
    donut.appendChild(centro);

    const legenda = document.createElement("div");
    legenda.className = "grafico-legenda";

    legenda.appendChild(
        criarItemLegenda("OPs pendentes", totalOP, "#00e58b")
    );

    legenda.appendChild(
        criarItemLegenda("OSs pendentes", totalOS, "#28b8ff")
    );

    conteudo.append(donut, legenda);
    card.appendChild(conteudo);
    painel.appendChild(card);
}

// =====================================================
// GRÁFICO 2 - OPs POR RECURSO
// =====================================================

function renderizarGraficoRecursos(painel, ops) {
    const card = criarCardGrafico(
        "OPs por recurso",
        "Distribuição das ordens de produção por recurso"
    );

    const conteudo = document.createElement("div");
    conteudo.className = "grafico-conteudo";

    if (ops.length === 0) {
        conteudo.appendChild(criarMensagemGrafico(
            "Nenhuma OP encontrada."
        ));
        card.appendChild(conteudo);
        painel.appendChild(card);
        return;
    }

    const agrupamento = {};

    ops.forEach(op => {
        const recurso = String(op.recurso || "").trim() || "Não informado";

        agrupamento[recurso] = (agrupamento[recurso] || 0) + 1;
    });

    const recursos = Object.entries(agrupamento)
        .sort((a, b) => b[1] - a[1]);

    const maiorValor = Math.max(
        ...recursos.map(item => item[1]),
        1
    );

    const barras = document.createElement("div");
    barras.className = "grafico-barras";

    recursos.forEach(([recurso, quantidade]) => {
        const item = document.createElement("div");
        item.className = "grafico-barra-item";

        const topo = document.createElement("div");
        topo.className = "grafico-barra-topo";

        const nome = document.createElement("span");
        nome.className = "grafico-barra-nome";
        nome.textContent = recurso;

        const valor = document.createElement("strong");
        valor.className = "grafico-barra-valor";
        valor.textContent = quantidade;

        topo.append(nome, valor);

        const trilho = document.createElement("div");
        trilho.className = "grafico-barra-trilho";

        const preenchimento = document.createElement("div");
        preenchimento.className =
            "grafico-barra-preenchimento ciano";

        preenchimento.style.width =
            `${(quantidade / maiorValor) * 100}%`;

        trilho.appendChild(preenchimento);
        item.append(topo, trilho);
        barras.appendChild(item);
    });

    conteudo.appendChild(barras);
    card.appendChild(conteudo);
    painel.appendChild(card);
}

// =====================================================
// GRÁFICO 3 - CLASSIFICAÇÃO DAS OPs
// =====================================================

function renderizarGraficoClassificacao(painel, ops) {
    const card = criarCardGrafico(
        "Classificação das OPs",
        "Distribuição conforme as regras de prioridade do PCP"
    );

    const conteudo = document.createElement("div");
    conteudo.className = "grafico-conteudo";

    if (ops.length === 0) {
        conteudo.appendChild(criarMensagemGrafico(
            "Nenhuma OP encontrada."
        ));
        card.appendChild(conteudo);
        painel.appendChild(card);
        return;
    }

    const classificacoes = [
        {
            nome: "Data de corte",
            quantidade: ops.filter(
                op => op.classificacao === "Data de corte"
            ).length,
            classe: "azul"
        },
        {
            nome: "Aguardando outros processos",
            quantidade: ops.filter(
                op => op.prioridade === 35
            ).length,
            classe: "laranja"
        },
        {
            nome: "Qualidade",
            quantidade: ops.filter(
                op => op.prioridade === 40
            ).length,
            classe: "ciano"
        }
    ];

    const barras = document.createElement("div");
    barras.className = "grafico-barras";

    classificacoes.forEach(item => {
        const linha = document.createElement("div");
        linha.className = "grafico-barra-item";

        const topo = document.createElement("div");
        topo.className = "grafico-barra-topo";

        const nome = document.createElement("span");
        nome.className = "grafico-barra-nome";
        nome.textContent = item.nome;

        const valor = document.createElement("strong");
        valor.className = "grafico-barra-valor";
        valor.textContent = item.quantidade;

        topo.append(nome, valor);

        const trilho = document.createElement("div");
        trilho.className = "grafico-barra-trilho";

        const preenchimento = document.createElement("div");
        preenchimento.className =
            `grafico-barra-preenchimento ${item.classe}`;

        preenchimento.style.width =
            `${(item.quantidade / ops.length) * 100}%`;

        trilho.appendChild(preenchimento);
        linha.append(topo, trilho);
        barras.appendChild(linha);
    });

    conteudo.appendChild(barras);
    card.appendChild(conteudo);
    painel.appendChild(card);
}

// =====================================================
// CRIAR CARD DOS GRÁFICOS
// =====================================================

function criarCardGrafico(titulo, descricao) {
    const card = document.createElement("section");
    card.className = "grafico-card";

    const cabecalho = document.createElement("div");
    cabecalho.className = "grafico-cabecalho";

    const nome = document.createElement("h3");
    nome.textContent = titulo;

    const detalhe = document.createElement("p");
    detalhe.textContent = descricao;

    cabecalho.append(nome, detalhe);
    card.appendChild(cabecalho);

    return card;
}

// =====================================================
// CRIAR ITEM DA LEGENDA
// =====================================================

function criarItemLegenda(nome, quantidade, cor) {
    const item = document.createElement("div");
    item.className = "grafico-legenda-item";

    const identificacao = document.createElement("div");
    identificacao.style.display = "flex";
    identificacao.style.alignItems = "center";
    identificacao.style.gap = "9px";

    const marcador = document.createElement("span");
    marcador.className = "grafico-legenda-cor";
    marcador.style.backgroundColor = cor;

    const texto = document.createElement("span");
    texto.textContent = nome;

    const valor = document.createElement("strong");
    valor.textContent = quantidade;

    identificacao.append(marcador, texto);
    item.append(identificacao, valor);

    return item;
}

// =====================================================
// MENSAGEM PARA GRÁFICOS SEM DADOS
// =====================================================

function criarMensagemGrafico(mensagem) {
    const vazio = document.createElement("div");
    vazio.className = "grafico-vazio";
    vazio.textContent = mensagem;

    return vazio;
    
}
