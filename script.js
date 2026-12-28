
function prepararEmailRelatorio() {
    const botao = document.getElementById("btnPrepararEmail");

    // Destinatários removidos para não expor contatos internos
    // no repositório público do GitHub.
    const destinatariosPara = [];
    const destinatariosCc = [];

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
