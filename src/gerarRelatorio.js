import { fdata } from "./utils.js";

const AZUL = "FF152640";
const AZUL_SECAO = "FF2B5B84";
const BORDA = { style: "thin", color: { argb: "FFBBBBBB" } };
const BORDAS = { top: BORDA, left: BORDA, bottom: BORDA, right: BORDA };
const TIPO_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const COLUNAS = [
  { header: "Data", key: "data", width: 13 },
  { header: "Cliente", key: "nome", width: 28 },
  { header: "CPF/CNPJ", key: "documento", width: 22 },
  { header: "Telefone", key: "telefone", width: 20 },
  { header: "CEP", key: "cep", width: 13 },
  { header: "Rua", key: "rua", width: 28 },
  { header: "Número", key: "numero", width: 11 },
  { header: "Bairro", key: "bairro", width: 24 },
  { header: "Aparelho", key: "aparelho", width: 24 },
  { header: "Serviço", key: "servico", width: 25 },
  { header: "Detalhe", key: "detalhe", width: 30 },
  { header: "Valor", key: "valor", width: 16 },
];

async function carregarLogo() {
  const response = await fetch("/logo.png");
  if (!response.ok) throw new Error("Não foi possível carregar a logo.");

  const blob = await response.blob();
  const buffer = await blob.arrayBuffer();
  const dataUrl = await new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(new Error("Não foi possível ler a logo."));
    reader.readAsDataURL(blob);
  });

  return { buffer, dataUrl };
}

function periodo(mes) {
  if (!mes) return "Todos os períodos";
  const [ano, numero] = mes.split("-");
  return `${numero}/${ano}`;
}

function busca(filtros) {
  return filtros.busca ? `Busca: ${filtros.busca}` : "Busca: sem filtro";
}

function nomeArquivo(mes, extensao) {
  return `relatorio-servicos-${mes || "todos"}.${extensao}`;
}

function nomeArquivoOrdem(item, extensao) {
  const nome = (item.nome || "cliente")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-zA-Z0-9]+/g, "-")
    .replace(/^-|-$/g, "")
    .toLowerCase();
  const identificador = item.dt || (item.id ? item.id.slice(-6) : "servico");
  return `ordem-servico-${nome || "cliente"}-${identificador}.${extensao}`;
}

function formatarMoeda(valorEmCentavos) {
  return ((Number(valorEmCentavos) || 0) / 100).toLocaleString("pt-BR", {
    style: "currency",
    currency: "BRL",
  });
}

function linhaRelatorio(item) {
  const documento = item.cpf
    ? `${String(item.cpf).replace(/\D/g, "").length > 11 ? "CNPJ" : "CPF"} ${item.cpf}`
    : "";
  const aparelho = item.ap === "Outros" && item.apDetalhe ? item.apDetalhe : item.ap;
  return {
    data: fdata(item.dt || ""),
    nome: item.nome || "",
    documento,
    telefone: item.tel || "",
    cep: item.cep || "",
    rua: item.rua || "",
    numero: item.num || "",
    bairro: item.bairro || "",
    aparelho: aparelho || "",
    servico: item.servico || "",
    detalhe: item.detalhe || "",
    valor: (Number(item.vl) || 0) / 100,
  };
}

function criarPlanilhaExcelDesktop(wb, itens, filtros, logoId) {
  const ws = wb.addWorksheet("Relatório de serviços", {
    pageSetup: { paperSize: 9, orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws.columns = COLUNAS;
  ws.views = [{ state: "frozen", ySplit: 6 }];

  for (let r = 1; r <= 4; r++) {
    ws.getRow(r).height = r === 1 ? 26 : 20;
    for (let c = 1; c <= COLUNAS.length; c++)
      ws.getCell(r, c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  }
  ws.mergeCells("A1:C4");
  ws.mergeCells("D1:L4");
  ws.addImage(logoId, { tl: { col: 0.1, row: 0.1 }, ext: { width: 150, height: 112 } });

  const titulo = ws.getCell("D1");
  titulo.value = `RELATÓRIO COMPLETO DE SERVIÇOS\nPeríodo: ${periodo(filtros.mes)}\n${busca(filtros)}`;
  titulo.font = { color: { argb: "FFFFFFFF" }, bold: true, size: 14 };
  titulo.alignment = { vertical: "middle", horizontal: "left", wrapText: true, indent: 1 };
  ws.getRow(5).height = 8;

  const cabecalho = ws.getRow(6);
  cabecalho.values = COLUNAS.map((coluna) => coluna.header);
  cabecalho.height = 28;
  cabecalho.eachCell((celula) => {
    celula.font = { bold: true, color: { argb: "FFFFFFFF" } };
    celula.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL_SECAO } };
    celula.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
    celula.border = BORDAS;
  });

  let total = 0;
  itens.forEach((item, index) => {
    const dados = linhaRelatorio(item);
    total += Number(item.vl) || 0;
    const row = ws.addRow(COLUNAS.map((coluna) => (
      coluna.key === "valor" ? dados.valor : dados[coluna.key]
    )));
    row.height = 30;
    row.eachCell((celula, numero) => {
      celula.border = BORDAS;
      celula.alignment = {
        vertical: "middle",
        horizontal: numero === COLUNAS.length ? "right" : "left",
        wrapText: true,
      };
      if (index % 2 === 1)
        celula.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF4F7FA" } };
    });
    row.getCell(COLUNAS.length).numFmt = '"R$" #,##0.00';
  });

  const linhaTotal = ws.addRow([]);
  const linhaTotalNumero = linhaTotal.number;
  ws.mergeCells(`A${linhaTotalNumero}:K${linhaTotalNumero}`);
  ws.getCell(`A${linhaTotalNumero}`).value = `TOTAL — ${itens.length} ${itens.length === 1 ? "serviço" : "serviços"}`;
  ws.getCell(`L${linhaTotalNumero}`).value = total / 100;
  for (let c = 1; c <= COLUNAS.length; c++) {
    const celula = ws.getCell(linhaTotalNumero, c);
    celula.font = { bold: true, color: { argb: "FFFFFFFF" } };
    celula.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
    celula.border = BORDAS;
    celula.alignment = { vertical: "middle", horizontal: c === COLUNAS.length ? "right" : "left" };
  }
  ws.getCell(`L${linhaTotalNumero}`).numFmt = '"R$" #,##0.00';
  ws.autoFilter = { from: "A6", to: `L${Math.max(6, linhaTotalNumero - 1)}` };
}

function criarPlanilhaExcelCelular(wb, itens, filtros) {
  const ws = wb.addWorksheet("Celular", {
    pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws.columns = [{ width: 42 }];
  ws.views = [{ showGridLines: false }];

  const titulo = ws.addRow(["RELATÓRIO COMPLETO DE SERVIÇOS"]);
  titulo.height = 28;
  titulo.getCell(1).font = { bold: true, color: { argb: "FFFFFFFF" }, size: 14 };
  titulo.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  titulo.getCell(1).alignment = { vertical: "middle", wrapText: true };

  const contexto = ws.addRow([`Período: ${periodo(filtros.mes)} | ${busca(filtros)}`]);
  contexto.height = 30;
  contexto.getCell(1).font = { color: { argb: "FF26384A" }, size: 10 };
  contexto.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEAF1F8" } };
  contexto.getCell(1).alignment = { vertical: "middle", wrapText: true };
  ws.addRow([]).height = 8;

  itens.forEach((item, index) => {
    const dados = linhaRelatorio(item);
    const cabecalhoServico = ws.addRow([`SERVIÇO ${index + 1} — ${dados.data || "Sem data"}`]);
    cabecalhoServico.height = 24;
    cabecalhoServico.getCell(1).font = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
    cabecalhoServico.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL_SECAO } };
    cabecalhoServico.getCell(1).alignment = { vertical: "middle", wrapText: true };

    const endereco = [dados.rua, dados.numero].filter(Boolean).join(", ");
    const campos = [
      ["Cliente", dados.nome],
      ["CPF/CNPJ", dados.documento],
      ["Telefone", dados.telefone],
      ["CEP", dados.cep],
      ["Endereço", endereco],
      ["Bairro", dados.bairro],
      ["Aparelho", dados.aparelho],
      ["Serviço", dados.servico],
      ["Detalhe", dados.detalhe],
      ["Valor", formatarMoeda(item.vl)],
    ];

    campos.forEach(([rotulo, valor], campoIndex) => {
      const texto = `${rotulo}: ${valor || "—"}`;
      const linha = ws.addRow([texto]);
      linha.height = Math.max(22, Math.ceil(texto.length / 38) * 15);
      const celula = linha.getCell(1);
      celula.border = BORDAS;
      celula.alignment = { vertical: "middle", wrapText: true, indent: 1 };
      celula.font = { color: { argb: "FF14202B" }, size: 11 };
      if (campoIndex % 2 === 1)
        celula.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF4F7FA" } };
      if (rotulo === "Valor") celula.font = { bold: true, color: { argb: AZUL }, size: 11 };
    });
    ws.addRow([]).height = 8;
  });

  let total = 0;
  itens.forEach((item) => { total += Number(item.vl) || 0; });
  const totalCelular = ws.addRow([
    `TOTAL — ${itens.length} ${itens.length === 1 ? "serviço" : "serviços"}: ${formatarMoeda(total)}`,
  ]);
  totalCelular.height = 28;
  totalCelular.getCell(1).font = { bold: true, color: { argb: "FFFFFFFF" }, size: 12 };
  totalCelular.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  totalCelular.getCell(1).alignment = { vertical: "middle", wrapText: true };

}

export async function gerarRelatorioExcel(itens, filtros, layout) {
  if (layout !== "desktop" && layout !== "celular")
    throw new Error("Selecione uma versão válida do relatório.");

  const [{ default: ExcelJS }, { saveAs }] = await Promise.all([
    import("exceljs"),
    import("file-saver"),
  ]);
  const wb = new ExcelJS.Workbook();

  if (layout === "desktop") {
    const { buffer } = await carregarLogo();
    const logoId = wb.addImage({ buffer, extension: "png" });
    criarPlanilhaExcelDesktop(wb, itens, filtros, logoId);
  } else {
    criarPlanilhaExcelCelular(wb, itens, filtros);
  }

  const bufferXlsx = await wb.xlsx.writeBuffer();
  saveAs(new Blob([bufferXlsx], { type: TIPO_EXCEL }), nomeArquivo(filtros.mes, "xlsx"));
}

function criarPdfCelular(jsPDF, itens, filtros, dataUrl) {
  const pdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a5" });
  const largura = pdf.internal.pageSize.getWidth();
  const alturaPagina = pdf.internal.pageSize.getHeight();
  const margem = 8;
  const larguraConteudo = largura - margem * 2;
  const limiteInferior = alturaPagina - 14;
  const alturaLinha = 4.5;
  pdf.setFont("helvetica", "normal");
  pdf.setFontSize(7);
  const textoContexto = pdf.splitTextToSize(
    `Período: ${periodo(filtros.mes)} | ${busca(filtros)}`,
    largura - 46 - margem,
  );
  const alturaTopo = Math.max(30, 18 + textoContexto.length * 3.2);
  let y = 0;
  let total = 0;

  const desenharTopo = () => {
    pdf.setFillColor(21, 38, 64);
    pdf.rect(0, 0, largura, alturaTopo, "F");
    pdf.addImage(dataUrl, "PNG", margem, 3, 26, 20);
    pdf.setTextColor(255, 255, 255);
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(10);
    pdf.text("RELATÓRIO DE SERVIÇOS", 40, 9);
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(7);
    pdf.text(textoContexto, 40, 14);
    pdf.setFontSize(7);
    pdf.text(`${itens.length} ${itens.length === 1 ? "serviço" : "serviços"}`, largura - margem, alturaTopo - 3, { align: "right" });
    y = alturaTopo + 4;
  };

  const desenharCabecalhoServico = (numero, dados, valor, continuacao = false) => {
    pdf.setFillColor(43, 91, 132);
    pdf.rect(margem, y, larguraConteudo, 10, "F");
    pdf.setTextColor(255, 255, 255);
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(8);
    const titulo = `Serviço ${numero}${continuacao ? " (continuação)" : ""} · ${dados.data || "Sem data"}`;
    pdf.text(titulo, margem + 2, y + 6.5);
    pdf.setFontSize(9);
    pdf.text(formatarMoeda(valor), largura - margem - 2, y + 6.5, { align: "right" });
    y += 12;
  };

  const novaPagina = (numeroServico, dados, valor, continuacao = true) => {
    pdf.addPage("a5", "portrait");
    desenharTopo();
    desenharCabecalhoServico(numeroServico, dados, valor, continuacao);
  };

  desenharTopo();

  itens.forEach((item, index) => {
    const dados = linhaRelatorio(item);
    total += Number(item.vl) || 0;
    const endereco = [dados.rua, dados.numero].filter(Boolean).join(", ");
    const campos = [
      ["Cliente", dados.nome],
      ["CPF/CNPJ", dados.documento],
      ["Telefone", dados.telefone],
      ["CEP", dados.cep],
      ["Endereço", endereco],
      ["Bairro", dados.bairro],
      ["Aparelho", dados.aparelho],
      ["Serviço", dados.servico],
      ["Detalhe", dados.detalhe],
    ];
    if (y + 12 > limiteInferior) novaPagina(index + 1, dados, item.vl, false);
    else desenharCabecalhoServico(index + 1, dados, item.vl);

    campos.forEach(([rotulo, valor], campoIndex) => {
      pdf.setFont("helvetica", "normal");
      pdf.setFontSize(9);
      const linhas = pdf.splitTextToSize(
        `${rotulo}: ${valor || "—"}`,
        larguraConteudo - 6,
      );
      let inicio = 0;
      while (inicio < linhas.length) {
        const espacoDisponivel = limiteInferior - y - 2;
        if (espacoDisponivel < alturaLinha + 2) {
          novaPagina(index + 1, dados, item.vl);
          continue;
        }
        const linhasNestaPagina = Math.max(1, Math.floor((espacoDisponivel - 2) / alturaLinha));
        const parte = linhas.slice(inicio, inicio + linhasNestaPagina);
        const alturaCampo = parte.length * alturaLinha + 2;
        pdf.setDrawColor(187, 187, 187);
        pdf.setFillColor(campoIndex % 2 === 1 ? 244 : 255, campoIndex % 2 === 1 ? 247 : 255, campoIndex % 2 === 1 ? 250 : 255);
        pdf.rect(margem, y, larguraConteudo, alturaCampo, "FD");
        pdf.setTextColor(20, 32, 43);
        pdf.setFont("helvetica", "normal");
        pdf.setFontSize(9);
        pdf.text(parte, margem + 3, y + 4.5);
        y += alturaCampo + 1;
        inicio += parte.length;
      }
    });
    y += 3;
  });

  if (y + 12 > limiteInferior) {
    pdf.addPage("a5", "portrait");
    desenharTopo();
  }
  pdf.setFillColor(21, 38, 64);
  pdf.rect(margem, y, larguraConteudo, 11, "F");
  pdf.setTextColor(255, 255, 255);
  pdf.setFont("helvetica", "bold");
  pdf.setFontSize(9);
  pdf.text(`TOTAL — ${itens.length} ${itens.length === 1 ? "serviço" : "serviços"}`, margem + 2, y + 7);
  pdf.text(formatarMoeda(total), largura - margem - 2, y + 7, { align: "right" });

  const paginas = pdf.internal.getNumberOfPages();
  for (let pagina = 1; pagina <= paginas; pagina++) {
    pdf.setPage(pagina);
    pdf.setTextColor(90, 100, 110);
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(7);
    pdf.text(`Página ${pagina} de ${paginas}`, largura - margem, alturaPagina - 4, { align: "right" });
  }
  return pdf;
}

function criarPdfDesktop(jsPDF, itens, filtros, dataUrl) {
  const pdf = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
  const largura = pdf.internal.pageSize.getWidth();
  const alturaPagina = pdf.internal.pageSize.getHeight();
  const margem = 6;
  const larguras = [17, 34, 30, 25, 18, 43, 28, 25, 43, 22];
  const cabecalhos = ["Data", "Cliente", "CPF/CNPJ", "Telefone", "CEP", "Endereço", "Bairro", "Aparelho", "Serviço / detalhe", "Valor"];
  const larguraConteudo = largura - margem * 2;
  const alturaCabecalho = 8;
  let y = 0;
  let total = 0;

  const desenharTopo = () => {
    pdf.setFillColor(21, 38, 64);
    pdf.rect(0, 0, largura, 32, "F");
    pdf.addImage(dataUrl, "PNG", margem, 2, 32, 24);
    pdf.setTextColor(255, 255, 255);
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(13);
    pdf.text("RELATÓRIO COMPLETO DE SERVIÇOS", 42, 10);
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(8);
    pdf.text(`Período: ${periodo(filtros.mes)} | ${busca(filtros)}`, 42, 18);
    pdf.setFontSize(7);
    pdf.text(`${itens.length} ${itens.length === 1 ? "serviço" : "serviços"}`, largura - margem, 28, { align: "right" });

    y = 36;
    let x = margem;
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(6.5);
    cabecalhos.forEach((texto, i) => {
      pdf.setFillColor(43, 91, 132);
      pdf.setDrawColor(187, 187, 187);
      pdf.rect(x, y, larguras[i], alturaCabecalho, "FD");
      pdf.setTextColor(255, 255, 255);
      pdf.text(texto, x + 1, y + 5.2);
      x += larguras[i];
    });
    y += alturaCabecalho;
  };

  if (larguras.reduce((soma, larguraColuna) => soma + larguraColuna, 0) > larguraConteudo)
    throw new Error("As colunas do relatório excedem a largura da página.");
  desenharTopo();

  itens.forEach((item, index) => {
    const dados = linhaRelatorio(item);
    total += Number(item.vl) || 0;
    const endereco = [dados.rua, dados.numero].filter(Boolean).join(", ");
    const servico = [dados.servico, dados.detalhe].filter(Boolean).join(": ");
    const valores = [
      dados.data,
      dados.nome,
      dados.documento,
      dados.telefone,
      dados.cep,
      endereco,
      dados.bairro,
      dados.aparelho,
      servico,
      formatarMoeda(item.vl),
    ];
    const linhas = valores.map((valor, i) => {
      pdf.setFont("helvetica", "normal");
      pdf.setFontSize(6.5);
      return pdf.splitTextToSize(String(valor || ""), larguras[i] - 2);
    });
    const alturaLinha = Math.max(8, ...linhas.map((celula) => celula.length * 3 + 3));
    if (y + alturaLinha > alturaPagina - 14) {
      pdf.addPage("a4", "landscape");
      desenharTopo();
    }

    let x = margem;
    linhas.forEach((texto, i) => {
      pdf.setDrawColor(187, 187, 187);
      pdf.setFillColor(index % 2 === 1 ? 244 : 255, index % 2 === 1 ? 247 : 255, index % 2 === 1 ? 250 : 255);
      pdf.rect(x, y, larguras[i], alturaLinha, "FD");
      pdf.setTextColor(20, 32, 43);
      pdf.setFont("helvetica", "normal");
      pdf.setFontSize(6.5);
      pdf.text(texto, x + 1, y + 3.5);
      x += larguras[i];
    });
    y += alturaLinha;
  });

  if (y + 10 > alturaPagina - 8) {
    pdf.addPage("a4", "landscape");
    desenharTopo();
  }
  pdf.setFillColor(21, 38, 64);
  pdf.rect(margem, y, larguraConteudo, 9, "F");
  pdf.setTextColor(255, 255, 255);
  pdf.setFont("helvetica", "bold");
  pdf.setFontSize(8);
  pdf.text(`TOTAL — ${itens.length} ${itens.length === 1 ? "serviço" : "serviços"}`, margem + 2, y + 6);
  pdf.text(formatarMoeda(total), largura - margem - 2, y + 6, { align: "right" });

  const paginas = pdf.internal.getNumberOfPages();
  for (let pagina = 1; pagina <= paginas; pagina++) {
    pdf.setPage(pagina);
    pdf.setTextColor(90, 100, 110);
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(7);
    pdf.text(`Página ${pagina} de ${paginas}`, largura - margem, alturaPagina - 4, { align: "right" });
  }
  return pdf;
}

export async function gerarRelatorioPdf(itens, filtros, layout) {
  if (layout !== "desktop" && layout !== "celular")
    throw new Error("Selecione uma versão válida do relatório.");

  const { jsPDF } = await import("jspdf");
  const { dataUrl } = await carregarLogo();
  const pdf = layout === "desktop"
    ? criarPdfDesktop(jsPDF, itens, filtros, dataUrl)
    : criarPdfCelular(jsPDF, itens, filtros, dataUrl);
  pdf.save(nomeArquivo(filtros.mes, "pdf"));
}

function camposOrdem(item) {
  const dados = linhaRelatorio(item);
  const endereco = [dados.rua, dados.numero].filter(Boolean).join(", ");
  const servico = [dados.servico, dados.detalhe].filter(Boolean).join(": ");
  return [
    ["Nome do cliente", dados.nome],
    [dados.documento.startsWith("CNPJ") ? "CNPJ" : "CPF", dados.documento.replace(/^(CPF|CNPJ)\s*/, "")],
    ["Telefone", dados.telefone],
    ["CEP", dados.cep],
    ["Rua / número", endereco],
    ["Bairro", dados.bairro],
    ["Aparelho", dados.aparelho],
    ["Serviço", servico],
    ["Data do serviço", dados.data],
    ["Valor total", formatarMoeda(item.vl)],
  ];
}

function criarOrdemExcelDesktop(wb, item, logoId) {
  const ws = wb.addWorksheet("Ordem de serviço", {
    pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 1 },
  });
  ws.columns = [{ width: 22 }, { width: 28 }, { width: 10 }, { width: 20 }, { width: 22 }];

  ws.mergeCells("A1:B5");
  ws.mergeCells("C1:E5");
  for (let row = 1; row <= 5; row++) {
    ws.getRow(row).height = 22;
    for (let column = 1; column <= 5; column++)
      ws.getCell(row, column).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  }
  ws.addImage(logoId, { tl: { col: 0.1, row: 0.1 }, ext: { width: 145, height: 110 } });
  const titulo = ws.getCell("C1");
  titulo.value = `ORDEM DE SERVIÇO\nData: ${fdata(item.dt || "")}`;
  titulo.font = { color: { argb: "FFFFFFFF" }, bold: true, size: 14 };
  titulo.alignment = { vertical: "middle", horizontal: "right", wrapText: true };

  const secao = (row, label) => {
    ws.mergeCells(`A${row}:E${row}`);
    const cell = ws.getCell(`A${row}`);
    cell.value = label;
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL_SECAO } };
    cell.alignment = { vertical: "middle", indent: 1 };
    ws.getRow(row).height = 22;
  };
  const campo = (row, label, value) => {
    ws.mergeCells(`B${row}:E${row}`);
    ws.getCell(`A${row}`).value = label;
    ws.getCell(`A${row}`).font = { bold: true };
    ws.getCell(`A${row}`).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEAF1F8" } };
    ws.getCell(`B${row}`).value = value || "";
    for (let column = 1; column <= 5; column++) {
      ws.getCell(row, column).border = BORDAS;
      ws.getCell(row, column).alignment = { vertical: "middle", wrapText: true };
    }
    ws.getRow(row).height = label === "Serviço" ? 36 : 24;
  };

  secao(7, "1. DADOS DO CLIENTE");
  camposOrdem(item).slice(0, 6).forEach(([label, value], index) => campo(8 + index, label, value));
  secao(15, "2. APARELHO E SERVIÇO");
  campo(16, "Aparelho", camposOrdem(item)[6][1]);
  campo(17, "Serviço", camposOrdem(item)[7][1]);
  secao(19, "3. DATA E VALOR");
  campo(20, "Data do serviço", camposOrdem(item)[8][1]);
  campo(21, "Valor total", camposOrdem(item)[9][1]);
  ws.getCell("B21").font = { bold: true, size: 12 };

  ws.mergeCells("A25:B25");
  ws.mergeCells("D25:E25");
  ws.getCell("A25").value = "______________________________\nCJ Assistência Técnica";
  ws.getCell("D25").value = "______________________________\nCliente / responsável";
  ["A25", "D25"].forEach((address) => {
    ws.getCell(address).alignment = { horizontal: "center", vertical: "middle", wrapText: true };
  });
  ws.getRow(25).height = 38;
  return ws;
}

function criarOrdemExcelCelular(wb, item, logoId) {
  const ws = wb.addWorksheet("Ordem - celular", {
    pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 1 },
  });
  ws.columns = [{ width: 42 }];
  ws.views = [{ showGridLines: false }];
  ws.mergeCells("A1:A4");
  for (let row = 1; row <= 4; row++) {
    ws.getRow(row).height = 24;
    ws.getCell(row, 1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  }
  ws.addImage(logoId, { tl: { col: 0.03, row: 0.03 }, ext: { width: 100, height: 76 } });
  const titulo = ws.addRow([`ORDEM DE SERVIÇO\n${item.nome || "Cliente"}\nData: ${fdata(item.dt || "")}`]).getCell(1);
  titulo.font = { bold: true, color: { argb: "FFFFFFFF" }, size: 12 };
  titulo.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  titulo.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
  ws.getRow(5).height = 54;
  ws.addRow([]).height = 8;

  const campos = camposOrdem(item);
  const secao = (label) => {
    const row = ws.addRow([label]);
    row.height = 24;
    row.getCell(1).font = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
    row.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL_SECAO } };
    row.getCell(1).alignment = { vertical: "middle", wrapText: true };
  };
  const campo = ([label, value], index) => {
    const text = `${label}: ${value || "—"}`;
    const row = ws.addRow([text]);
    row.height = Math.max(24, Math.ceil(text.length / 38) * 16);
    const cell = row.getCell(1);
    cell.border = BORDAS;
    cell.alignment = { vertical: "middle", wrapText: true, indent: 1 };
    cell.font = { color: { argb: "FF14202B" }, size: 11 };
    if (index % 2) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF4F7FA" } };
    if (label === "Valor total") cell.font = { bold: true, color: { argb: AZUL }, size: 12 };
  };

  secao("1. DADOS DO CLIENTE");
  campos.slice(0, 6).forEach(campo);
  secao("2. APARELHO E SERVIÇO");
  campos.slice(6, 8).forEach(campo);
  secao("3. DATA E VALOR");
  campos.slice(8).forEach(campo);
  ws.addRow([]).height = 24;
  const assinatura = ws.addRow(["______________________________\nCJ Assistência Técnica"]);
  assinatura.height = 38;
  assinatura.getCell(1).alignment = { horizontal: "center", vertical: "middle", wrapText: true };
  const cliente = ws.addRow(["______________________________\nCliente / responsável"]);
  cliente.height = 38;
  cliente.getCell(1).alignment = { horizontal: "center", vertical: "middle", wrapText: true };
  return ws;
}

export async function gerarOrdemServicoExcel(item, layout) {
  if (layout !== "desktop" && layout !== "celular")
    throw new Error("Selecione uma versão válida da ordem de serviço.");

  const [{ default: ExcelJS }, { saveAs }, { buffer }] = await Promise.all([
    import("exceljs"),
    import("file-saver"),
    carregarLogo(),
  ]);
  const wb = new ExcelJS.Workbook();
  const logoId = wb.addImage({ buffer, extension: "png" });
  if (layout === "desktop") criarOrdemExcelDesktop(wb, item, logoId);
  else criarOrdemExcelCelular(wb, item, logoId);

  const contents = await wb.xlsx.writeBuffer();
  saveAs(new Blob([contents], { type: TIPO_EXCEL }), nomeArquivoOrdem(item, "xlsx"));
}

function criarOrdemPdf(jsPDF, item, layout, dataUrl) {
  const pdf = new jsPDF({
    orientation: "portrait",
    unit: "mm",
    format: layout === "celular" ? "a5" : "a4",
  });
  const largura = pdf.internal.pageSize.getWidth();
  const altura = pdf.internal.pageSize.getHeight();
  const margem = layout === "celular" ? 9 : 18;
  const larguraConteudo = largura - margem * 2;
  const tamanhoFonte = layout === "celular" ? 10 : 12;
  const alturaCampo = layout === "celular" ? 8 : 10;
  let y = 0;

  const topo = () => {
    const alturaTopo = layout === "celular" ? 30 : 42;
    pdf.setFillColor(21, 38, 64);
    pdf.rect(0, 0, largura, alturaTopo, "F");
    pdf.addImage(dataUrl, "PNG", margem, 3, layout === "celular" ? 27 : 36, layout === "celular" ? 21 : 28);
    pdf.setTextColor(255, 255, 255);
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(layout === "celular" ? 10 : 15);
    pdf.text("ORDEM DE SERVIÇO", margem + (layout === "celular" ? 32 : 43), 10);
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(layout === "celular" ? 8 : 10);
    pdf.text(fdata(item.dt || ""), margem + (layout === "celular" ? 32 : 43), 18);
    y = alturaTopo + (layout === "celular" ? 6 : 10);
  };
  const secao = (label) => {
    const alturaSecao = layout === "celular" ? 9 : 11;
    if (y + alturaSecao + alturaCampo > altura - margem - 20) {
      pdf.addPage(layout === "celular" ? "a5" : "a4", "portrait");
      topo();
    }
    pdf.setFillColor(43, 91, 132);
    pdf.rect(margem, y, larguraConteudo, alturaSecao, "F");
    pdf.setTextColor(255, 255, 255);
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(layout === "celular" ? 9 : 11);
    pdf.text(label, margem + 2, y + (layout === "celular" ? 6 : 7.5));
    y += layout === "celular" ? 11 : 14;
  };
  const campo = (label, value, index) => {
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(tamanhoFonte);
    const text = `${label}: ${value || "—"}`;
    const lines = pdf.splitTextToSize(text, larguraConteudo - 6);
    const height = Math.max(alturaCampo, lines.length * (layout === "celular" ? 4.5 : 5) + 3);
    if (y + height > altura - margem - 20) {
      pdf.addPage(layout === "celular" ? "a5" : "a4", "portrait");
      topo();
    }
    pdf.setDrawColor(187, 187, 187);
    pdf.setFillColor(index % 2 ? 244 : 255, index % 2 ? 247 : 255, index % 2 ? 250 : 255);
    pdf.rect(margem, y, larguraConteudo, height, "FD");
    pdf.setTextColor(20, 32, 43);
    pdf.text(lines, margem + 3, y + (layout === "celular" ? 5.5 : 6.5));
    y += height;
  };

  topo();
  secao("1. DADOS DO CLIENTE");
  camposOrdem(item).slice(0, 6).forEach(([label, value], index) => campo(label, value, index));
  secao("2. APARELHO E SERVIÇO");
  camposOrdem(item).slice(6, 8).forEach(([label, value], index) => campo(label, value, index + 6));
  secao("3. DATA E VALOR");
  camposOrdem(item).slice(8).forEach(([label, value], index) => campo(label, value, index + 8));

  const assinaturaAltura = layout === "celular" ? 18 : 24;
  if (y + assinaturaAltura + margem > altura) {
    pdf.addPage(layout === "celular" ? "a5" : "a4", "portrait");
    topo();
  }
  y += layout === "celular" ? 12 : 20;
  pdf.setTextColor(20, 32, 43);
  pdf.setFont("helvetica", "normal");
  pdf.setFontSize(layout === "celular" ? 8 : 10);
  const meio = largura / 2;
  pdf.line(margem, y, meio - 5, y);
  pdf.line(meio + 5, y, largura - margem, y);
  pdf.text("CJ Assistência Técnica", (margem + meio - 5) / 2, y + 5, { align: "center" });
  pdf.text("Cliente / responsável", (meio + 5 + largura - margem) / 2, y + 5, { align: "center" });
  return pdf;
}

async function montarOrdemServicoPdf(item, layout) {
  if (layout !== "desktop" && layout !== "celular")
    throw new Error("Selecione uma versão válida da ordem de serviço.");

  const [{ jsPDF }, { dataUrl }] = await Promise.all([
    import("jspdf"),
    carregarLogo(),
  ]);
  return criarOrdemPdf(jsPDF, item, layout, dataUrl);
}

export async function gerarOrdemServicoPdf(item, layout) {
  const pdf = await montarOrdemServicoPdf(item, layout);
  pdf.save(nomeArquivoOrdem(item, "pdf"));
}

export async function compartilharOrdemServicoPdf(item, layout) {
  const pdf = await montarOrdemServicoPdf(item, layout);
  const nome = nomeArquivoOrdem(item, "pdf");
  const blob = pdf.output("blob");
  const arquivo = new File([blob], nome, { type: "application/pdf" });

  if (
    typeof navigator.share === "function" &&
    typeof navigator.canShare === "function" &&
    navigator.canShare({ files: [arquivo] })
  ) {
    await navigator.share({
      files: [arquivo],
      title: `Ordem de serviço - ${item.nome || "Cliente"}`,
      text: `Ordem de serviço em PDF para ${item.nome || "Cliente"}`,
    });
    return true;
  }

  pdf.save(nome);
  return false;
}
