/* =====================================================
   PCP DASHBOARD - MULTIACOS
   INTEGRACAO COM A MACRO CORACAO
===================================================== */

/* 1. DADOS INICIAIS E ARMAZENAMENTO */

const dadosIniciaisOP = [
    { numero: "OP-1001", cliente: "Metalúrgica Alfa", descricao: "Chapa de aço carbono", entrega: "2026-12-18", status: "Em produção" },
    { numero: "OP-1002", cliente: "Indústria Beta", descricao: "Conjunto estrutural", entrega: "2026-12-19", status: "Aguardando processo" },
    { numero: "OP-1003", cliente: "Empresa Gama", descricao: "Peça industrial", entrega: "2026-12-20", status: "Qualidade" },
    { numero: "OP-1004", cliente: "Metalúrgica Alfa", descricao: "Perfil metálico", entrega: "2026-12-22", status: "Em produção" },
    { numero: "OP-1005", cliente: "Indústria Delta", descricao: "Componente metálico", entrega: "2026-12-23", status: "Pendente de lançamento" }
];

function carregarDados(chave, dadosIniciais) {
    const salvo = localStorage.getItem(chave);

    if (salvo) {
        try {
            const dados = JSON.parse(salvo);
            if (Array.isArray(dados)) return dados;
        } catch (erro) {
            console.error(`Erro ao carregar ${chave}:`, erro);
        }
    }

    localStorage.setItem(chave, JSON.stringify(dadosIniciais));
    return [...dadosIniciais];
}

let ordensManuais = carregarDados("pcp_ordens_producao", dadosIniciaisOP);
let dadosERPImportados = carregarDados("pcp_dados_erp_completos", []);

/* Migração: recupera ERP salvo na versão anterior, se necessário. */
if (dadosERPImportados.length === 0) {
    dadosERPImportados = carregarDados("pcp_ordens_erp", []);
}

let ordensERP = processarOPsERP(dadosERPImportados, dataLocal(new Date()));
let ordensServico = carregarDados("pcp_ordens_servico", []);
let indiceEdicao = null;


/* 2. FUNÇÕES BÁSICAS */

function dataLocal(data) {
    return new Date(data.getFullYear(), data.getMonth(), data.getDate());
}

function formatarISO(data) {
    const ano = data.getFullYear();
    const mes = String(data.getMonth() + 1).padStart(2, "0");
    const dia = String(data.getDate()).padStart(2, "0");
    return `${ano}-${mes}-${dia}`;
}

function dataDoISO(valor) {
    if (!valor) return null;
    const partes = String(valor).split("-").map(Number);
    if (partes.length !== 3 || partes.some(Number.isNaN)) return null;

    const data = new Date(partes[0], partes[1] - 1, partes[2]);
    return Number.isNaN(data.getTime()) ? null : data;
}

function formatarData(data) {
    if (!data) return "-";
    const partes = String(data).split("-");
    if (partes.length !== 3) return String(data);
    return `${partes[2]}/${partes[1]}/${partes[0]}`;
}

function normalizarDataERP(valor) {
    if (valor === null || valor === undefined || valor === "") return "";

    if (valor instanceof Date && !Number.isNaN(valor.getTime())) {
        return formatarISO(valor);
    }

    if (typeof valor === "number" && typeof XLSX !== "undefined") {
        const data = XLSX.SSF.parse_date_code(valor);
        if (!data) return "";
        return `${data.y}-${String(data.m).padStart(2, "0")}-${String(data.d).padStart(2, "0")}`;
    }

    const texto = String(valor).trim();
    const brasileira = texto.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);

    if (brasileira) {
        return `${brasileira[3]}-${brasileira[2].padStart(2, "0")}-${brasileira[1].padStart(2, "0")}`;
    }

    const iso = texto.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (iso) {
        return `${iso[1]}-${iso[2].padStart(2, "0")}-${iso[3].padStart(2, "0")}`;
    }

    return "";
}


/* 3. CLASSIFICAÇÃO ERP */

function classificarOP(ordem) {
    const prioridade = Number(ordem.prioridade);

    if (prioridade === 33) return "Depósito";
    if (prioridade === 35) return "Aguardando outros processos";
    if (prioridade === 40) return "Qualidade";
    if (Number.isInteger(prioridade) && prioridade >= 1 && prioridade <= 31) return "Prioridade normal";

    return "Não classificada";
}


/* 4. FERIADOS E DIA ÚTIL ANTERIOR */

function obterFeriados() {
    const campo = document.getElementById("feriados");
    if (!campo) return [];

    return campo.value
        .split(/[\n,;]+/)
        .map(item => item.trim())
        .filter(Boolean)
        .map(item => {
            const partes = item.split("/");
            if (partes.length !== 3) return "";
            const [dia, mes, ano] = partes;
            if (!dia || !mes || ano.length !== 4) return "";
            return `${ano}-${mes.padStart(2, "0")}-${dia.padStart(2, "0")}`;
        })
        .filter(Boolean);
}

function ehFeriado(data, feriados) {
    return feriados.includes(formatarISO(data));
}

function ultimoDiaUtilAnterior(dataReferencia, feriados) {
    const data = dataLocal(dataReferencia);
    data.setDate(data.getDate() - 1);

    while (data.getDay() === 0 || data.getDay() === 6 || ehFeriado(data, feriados)) {
        data.setDate(data.getDate() - 1);
    }

    return data;
}


/* 5. DATA DE CORTE - MESMA REGRA DE DATESERIAL DO VBA */

function calcularDataCorte(prioridade, dataHoje) {
    const dia = Number(prioridade);

    if (!Number.isInteger(dia) || dia < 1 || dia > 31) return null;

    const hoje = dataLocal(dataHoje);
    let ano = hoje.getFullYear();
    let mes = hoje.getMonth();

    /* Se o dia de prioridade ainda não chegou neste mês,
       a referência é o mês anterior. */
    if (dia > hoje.getDate()) {
        mes--;
    }

    /*
      O construtor Date ajusta dias que ultrapassam o mês,
      reproduzindo o comportamento de DateSerial do VBA.
      Exemplo: dia 31 em um mês de 30 dias passa para o mês seguinte.
    */
    return new Date(ano, mes, dia);
}

function calcularDias(dataCorte, dataHoje) {
    const diferenca = dataLocal(dataHoje).getTime() - dataLocal(dataCorte).getTime();
    return Math.floor(diferenca / 86400000);
}


/* 6. LEITURA DOS ARQUIVOS EXCEL */

async function lerArquivoExcel(arquivo) {
    if (!arquivo) throw new Error("Arquivo não selecionado.");
    if (typeof XLSX === "undefined") throw new Error("A biblioteca de leitura do Excel não foi carregada.");

    const buffer = await arquivo.arrayBuffer();
    return XLSX.read(buffer, { type: "array", cellDates: true });
}

function obterLinhasPlanilha(workbook, nomePreferido) {
    const nome = workbook.SheetNames.find(
        item => item.toLowerCase().trim() === nomePreferido.toLowerCase()
    ) || workbook.SheetNames[0];

    if (!nome) throw new Error("Nenhuma aba encontrada no arquivo.");

    return XLSX.utils.sheet_to_json(workbook.Sheets[nome], {
        header: 1,
        defval: ""
    });
}

function localizarCabecalhoERP(dados) {
    const normalizar = texto => String(texto ?? "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toLowerCase()
        .trim();

    for (let i = 0; i < Math.min(dados.length, 15); i++) {
        const colunaA = normalizar(dados[i][0]);
        const colunaB = normalizar(dados[i][1]);

        if (colunaA.includes("recurso") && colunaB.includes("ordem")) {
            return i;
        }
    }

    return 0;
}


/* 7. CONVERTER AS 12 COLUNAS DO ERP */

function converterLinhaERP(linha) {
    const numero = String(linha[1] ?? "").trim();
    if (!numero) return null;

    const prioridadeTexto = String(linha[5] ?? "").trim();
    const prioridade = prioridadeTexto !== "" && Number.isFinite(Number(prioridadeTexto))
        ? Number(prioridadeTexto)
        : null;

    return {
        numero,
        recurso: String(linha[0] ?? "").trim(),
        lotePai: String(linha[2] ?? "").trim(),
        descricao: String(linha[3] ?? "").trim(),
        quantidade: linha[4] ?? "",
        prioridade,
        statusERP: String(linha[6] ?? "").trim(),
        entrega: normalizarDataERP(linha[7]),
        cliente: String(linha[8] ?? "").trim(),
        inicioProcesso: normalizarDataERP(linha[9]),
        finalizacaoProcesso: normalizarDataERP(linha[10]),
        localizacao: String(linha[11] ?? "").trim(),
        classificacao: classificarOP({ prioridade }),
        origem: "ERP"
    };
}


/* 8. REGRAS DE PENDÊNCIA DA MACRO CORAÇÃO */

function processarOPsERP(dados, dataHoje) {
    const resultado = [];

    dados.forEach(ordem => {
        const prioridade = Number(ordem.prioridade);

        /* A macro só considera prioridades de 1 a 31.
           Assim, 33, 35 e 40 não entram neste relatório. */
        if (!Number.isInteger(prioridade) || prioridade < 1 || prioridade > 31) return;

        const dataCorte = calcularDataCorte(prioridade, dataHoje);
        if (!dataCorte) return;

        /* A macro inclui somente data de corte anterior a hoje. */
        if (dataCorte >= dataLocal(dataHoje)) return;

        resultado.push({
            ...ordem,
            dataCorte: formatarISO(dataCorte),
            dias: calcularDias(dataCorte, dataHoje),
            classificacao: "Pendência de corte",
            origem: "ERP"
        });
    });

    resultado.sort((a, b) => {
        const corteA = dataDoISO(a.dataCorte);
        const corteB = dataDoISO(b.dataCorte);
        const diferencaCorte = corteA - corteB;

        if (diferencaCorte !== 0) return diferencaCorte;

        const entregaA = dataDoISO(a.entrega);
        const entregaB = dataDoISO(b.entrega);

        if (!entregaA && !entregaB) return 0;
        if (!entregaA) return 1;
        if (!entregaB) return -1;

        return entregaA - entregaB;
    });

    return resultado;
}


/* 9. CRUZAMENTO DE ORDENS DE SERVIÇO */

function normalizarOS(valor) {
    let numero = String(valor ?? "")
        .replace(/\u00a0/g, " ")
        .replace(/\t/g, "")
        .trim();

    if (!numero) return "";

    const posicaoBarra = numero.indexOf("/");
    if (posicaoBarra >= 0) numero = numero.substring(0, posicaoBarra);

    return numero.trim();
}

function localizarAbaSeparacao(workbook, dataBusca) {
    const nomeAba = String(dataBusca.getDate()).padStart(2, "0");
    return workbook.SheetNames.find(nome => nome.trim() === nomeAba);
}

function obterOSsFinalizadas(workbook, dataBusca) {
    const nomeAba = localizarAbaSeparacao(workbook, dataBusca);

    if (!nomeAba) {
        throw new Error(`A aba ${String(dataBusca.getDate()).padStart(2, "0")} não foi encontrada no arquivo de Separação.`);
    }

    const dados = XLSX.utils.sheet_to_json(workbook.Sheets[nomeAba], {
        header: 1,
        defval: ""
    });

    const osAprovadas = new Set();

    /* A macro começa na linha 8: índice 7 no JavaScript.
       B = cliente, C = OS, F = quantidade, M = quantidade concluída. */
    for (let i = 7; i < dados.length; i++) {
        const linha = dados[i];
        const numeroOS = String(linha[2] ?? "").trim();
        const cliente = String(linha[1] ?? "").trim();
        const quantidade = Number(linha[5]);
        const finalizada = Number(linha[12]);

        if (!numeroOS || !cliente) continue;
        if (!Number.isFinite(quantidade) || !Number.isFinite(finalizada)) continue;

        if (finalizada >= quantidade) {
            const numeroBase = normalizarOS(numeroOS);
            if (numeroBase) osAprovadas.add(numeroBase);
        }
    }

    return osAprovadas;
}

function processarOSs(dadosRelOS, osAprovadas) {
    const resultado = [];
    const adicionadas = new Set();

    /* RELATORIO OS: dados começam na linha 3.
       A = número da OS, C = cliente, E = entrega. */
    for (let i = 2; i < dadosRelOS.length; i++) {
        const linha = dadosRelOS[i];
        const numeroOriginal = String(linha[0] ?? "").trim();
        if (!numeroOriginal) continue;

        const numeroBase = normalizarOS(numeroOriginal);
        if (!numeroBase || !osAprovadas.has(numeroBase) || adicionadas.has(numeroBase)) continue;

        resultado.push({
            numero: numeroBase,
            cliente: String(linha[2] ?? "").trim(),
            descricao: "Ordem de Serviço",
            entrega: normalizarDataERP(linha[4]),
            recurso: "",
            prioridade: "",
            dataCorte: "",
            dias: "",
            status: "Finalizada na Separação",
            classificacao: "OS aprovada no cruzamento",
            origem: "OS"
        });

        adicionadas.add(numeroBase);
    }

    return resultado;
}


/* 10. IMPORTAR E PROCESSAR RELATÓRIOS */

async function importarRelatorios() {
    const mensagem = document.getElementById("mensagemImportacao");
    const resumo = document.getElementById("resumoImportacao");
    const botao = document.getElementById("btnImportarERP");

    const arquivoERP = document.getElementById("arquivoERP").files[0];
    const arquivoRelOS = document.getElementById("arquivoRelOS").files[0];
    const arquivoSeparacao = document.getElementById("arquivoSeparacao").files[0];

    if (!arquivoERP) {
        alert("Selecione o relatório ERP.");
        return;
    }

    botao.disabled = true;
    mensagem.textContent = "Processando relatórios...";
    resumo.textContent = "";

    try {
        const dataHoje = dataLocal(new Date());
        const feriados = obterFeriados();

        /* IMPORTAÇÃO ERP */
        const workbookERP = await lerArquivoExcel(arquivoERP);
        const dadosERP = obterLinhasPlanilha(workbookERP, "RELATORIO ERP");
        const cabecalhoERP = localizarCabecalhoERP(dadosERP);
        const linhasERP = dadosERP.slice(cabecalhoERP + 1);

        const importadas = linhasERP.map(converterLinhaERP).filter(Boolean);

        if (importadas.length === 0) {
            throw new Error("Nenhuma OP foi encontrada. Confira se selecionou a aba/relatório correto.");
        }

        /* Mantém somente a última ocorrência de cada número de OP. */
        const mapaERP = new Map();
        importadas.forEach(ordem => mapaERP.set(ordem.numero, ordem));
        const novasImportadas = Array.from(mapaERP.values());

        const novasPendencias = processarOPsERP(novasImportadas, dataHoje);

        /* IMPORTAÇÃO OS: se os dois arquivos forem escolhidos,
           faz o cruzamento. Se não forem, preserva a última importação de OS. */
        let novasOS = ordensServico;
        let dataBuscaOS = null;
        let mensagemOS = "Cruzamento de OS não executado; os dados de OS anteriores foram mantidos.";

        if (arquivoRelOS && arquivoSeparacao) {
            dataBuscaOS = ultimoDiaUtilAnterior(dataHoje, feriados);

            const workbookSeparacao = await lerArquivoExcel(arquivoSeparacao);
            const osAprovadas = obterOSsFinalizadas(workbookSeparacao, dataBuscaOS);

            const workbookRelOS = await lerArquivoExcel(arquivoRelOS);
            const dadosRelOS = obterLinhasPlanilha(workbookRelOS, "RELATORIO OS");

            novasOS = processarOSs(dadosRelOS, osAprovadas);
            mensagemOS = `${novasOS.length} OS(s) incluída(s) no cruzamento.`;
        } else if (Boolean(arquivoRelOS) !== Boolean(arquivoSeparacao)) {
            mensagemOS = "Para cruzar as OSs, selecione tanto o RELATORIO OS quanto o arquivo de Separação. As OSs anteriores foram mantidas.";
        }

        /* Atualiza os dados somente após concluir o processamento. */
        dadosERPImportados = novasImportadas;
        ordensERP = novasPendencias;
        ordensServico = novasOS;

        salvarDados();
        atualizarIndicadores();
        carregarTabelaOP();

        mensagem.textContent = "Relatórios processados com sucesso!";
        resumo.textContent =
            `Linhas ERP identificadas: ${novasImportadas.length}. ` +
            `OPs pendentes pela regra da macro: ${novasPendencias.length}. ` +
            `OSs exibidas: ${novasOS.length}. ` +
            mensagemOS +
            (dataBuscaOS ? ` Data de Separação consultada: ${formatarData(formatarISO(dataBuscaOS))}.` : "");

    } catch (erro) {
        console.error("Erro na integração:", erro);
        mensagem.textContent = `Erro no processamento: ${erro.message}`;
        resumo.textContent = "Os dados anteriores foram preservados.";
    } finally {
        botao.disabled = false;
    }
}


/* 11. SALVAR DADOS */

function salvarDados() {
    localStorage.setItem("pcp_ordens_producao", JSON.stringify(ordensManuais));
    localStorage.setItem("pcp_dados_erp_completos", JSON.stringify(dadosERPImportados));
    localStorage.setItem("pcp_ordens_erp", JSON.stringify(ordensERP));
    localStorage.setItem("pcp_ordens_servico", JSON.stringify(ordensServico));
}


/* 12. REUNIR ORDENS E ATUALIZAR INDICADORES */

function obterTodasOrdens() {
    const manuais = ordensManuais.map(ordem => ({ ...ordem, origem: "Manual" }));
    return [...manuais, ...ordensERP, ...ordensServico];
}

function atualizarIndicadores() {
    const totalOP = ordensManuais.length + ordensERP.length;
    const totalOS = ordensServico.length;

    const totalPendencias = ordensERP.length + ordensManuais.filter(ordem =>
        ordem.status === "Pendente de lançamento" ||
        ordem.status === "Aguardando processo"
    ).length;

    const totalProducao = ordensManuais.filter(ordem => ordem.status === "Em produção").length;

    document.getElementById("totalOP").textContent = totalOP;
    document.getElementById("totalOS").textContent = totalOS;
    document.getElementById("totalPendencias").textContent = totalPendencias;
    document.getElementById("totalProducao").textContent = totalProducao;
}


/* 13. TABELA */

function carregarTabelaOP() {
    const tabela = document.getElementById("tabelaOP");
    tabela.innerHTML = "";

    const ordens = obterTodasOrdens();

    if (ordens.length === 0) {
        tabela.innerHTML = '<tr><td colspan="10">Nenhuma ordem encontrada.</td></tr>';
        return;
    }

    ordens.forEach(ordem => {
        const linha = document.createElement("tr");

        const campos = [
            ordem.numero || "-",
            ordem.cliente || "-",
            ordem.descricao || "-",
            formatarData(ordem.entrega),
            ordem.prioridade ?? "-",
            formatarData(ordem.dataCorte),
            ordem.dias ?? "-",
            ordem.status || ordem.statusERP || ordem.classificacao || classificarOP(ordem),
            ordem.origem || "-"
        ];

        campos.forEach((valor, indice) => {
            const celula = document.createElement("td");
            celula.textContent = valor;

            if (indice === 8) {
                celula.className = ordem.origem === "ERP"
                    ? "origem-erp"
                    : ordem.origem === "OS"
                        ? "origem-os"
                        : "origem-manual";
            }

            linha.appendChild(celula);
        });

        const acoes = document.createElement("td");

        if (ordem.origem === "Manual") {
            /* Busca pelo número, pois obterTodasOrdens cria cópias dos objetos. */
            const indiceManual = ordensManuais.findIndex(item => item.numero === ordem.numero);

            const editar = document.createElement("button");
            editar.type = "button";
            editar.textContent = "Editar";
            editar.className = "btn-editar";
            editar.addEventListener("click", () => editarOP(indiceManual));

            const excluir = document.createElement("button");
            excluir.type = "button";
            excluir.textContent = "Excluir";
            excluir.className = "btn-excluir";
            excluir.addEventListener("click", () => excluirOP(indiceManual));

            acoes.append(editar, excluir);
        } else {
            acoes.textContent = "Importado";
        }

        linha.appendChild(acoes);
        tabela.appendChild(linha);
    });
}


/* 14. CADASTRO E EDIÇÃO MANUAL */

function limparFormularioEdicao() {
    indiceEdicao = null;
    document.getElementById("formOP").reset();
    document.getElementById("numeroOP").readOnly = false;
    document.querySelector("#formOP button[type='submit']").textContent = "+ Cadastrar OP";
    removerBotaoCancelar();
}

function cadastrarOP(evento) {
    evento.preventDefault();

    const numero = document.getElementById("numeroOP").value.trim().toUpperCase();
    const cliente = document.getElementById("clienteOP").value.trim();
    const descricao = document.getElementById("descricaoOP").value.trim();
    const entrega = document.getElementById("entregaOP").value;
    const status = document.getElementById("statusOP").value;

    const duplicada = obterTodasOrdens().some(
        ordem => String(ordem.numero).toUpperCase() === numero
    );

    if (duplicada) {
        alert("Já existe uma ordem com esse número!");
        return;
    }

    ordensManuais.push({ numero, cliente, descricao, entrega, status });
    salvarDados();
    atualizarIndicadores();
    carregarTabelaOP();
    document.getElementById("formOP").reset();
    alert("OP cadastrada com sucesso!");
}

function editarOP(indice) {
    const ordem = ordensManuais[indice];
    if (!ordem) return;

    document.getElementById("numeroOP").value = ordem.numero;
    document.getElementById("clienteOP").value = ordem.cliente;
    document.getElementById("descricaoOP").value = ordem.descricao;
    document.getElementById("entregaOP").value = ordem.entrega;
    document.getElementById("statusOP").value = ordem.status;

    indiceEdicao = indice;
    document.getElementById("numeroOP").readOnly = true;
    document.querySelector("#formOP button[type='submit']").textContent = "Salvar alterações";
    adicionarBotaoCancelar();

    document.querySelector(".cadastro-section").scrollIntoView({ behavior: "smooth" });
}

function salvarEdicaoOP() {
    if (indiceEdicao === null) return;

    const ordem = ordensManuais[indiceEdicao];
    if (!ordem) return;

    ordem.cliente = document.getElementById("clienteOP").value.trim();
    ordem.descricao = document.getElementById("descricaoOP").value.trim();
    ordem.entrega = document.getElementById("entregaOP").value;
    ordem.status = document.getElementById("statusOP").value;

    salvarDados();
    atualizarIndicadores();
    carregarTabelaOP();
    limparFormularioEdicao();
    alert("OP atualizada com sucesso!");
}

function cancelarEdicao() {
    limparFormularioEdicao();
}

function adicionarBotaoCancelar() {
    if (document.getElementById("btnCancelarEdicao")) return;

    const botao = document.createElement("button");
    botao.type = "button";
    botao.id = "btnCancelarEdicao";
    botao.className = "btn-excluir";
    botao.textContent = "Cancelar edição";
    botao.addEventListener("click", cancelarEdicao);

    document.getElementById("formOP").appendChild(botao);
}

function removerBotaoCancelar() {
    const botao = document.getElementById("btnCancelarEdicao");
    if (botao) botao.remove();
}

function excluirOP(indice) {
    const ordem = ordensManuais[indice];
    if (!ordem) return;

    if (!confirm(`Deseja realmente excluir ${ordem.numero}?`)) return;

    ordensManuais.splice(indice, 1);

    if (indiceEdicao === indice) {
        limparFormularioEdicao();
    } else if (indiceEdicao !== null && indiceEdicao > indice) {
        indiceEdicao--;
    }

    salvarDados();
    atualizarIndicadores();
    carregarTabelaOP();
}


/* 15. INICIALIZAÇÃO */

function iniciarSistema() {
    document.getElementById("formOP").addEventListener("submit", evento => {
        if (indiceEdicao !== null) {
            evento.preventDefault();
            salvarEdicaoOP();
        } else {
            cadastrarOP(evento);
        }
    });

    document.getElementById("btnImportarERP").addEventListener("click", importarRelatorios);

    atualizarIndicadores();
    carregarTabelaOP();
}

iniciarSistema();