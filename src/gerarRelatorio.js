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

export async function gerarRelatorioExcel(itens, filtros) {
  const [{ default: ExcelJS }, { saveAs }] = await Promise.all([
    import("exceljs"),
    import("file-saver"),
  ]);
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Relatório de serviços", {
    pageSetup: { paperSize: 9, orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws.columns = COLUNAS;
  ws.views = [{ state: "frozen", ySplit: 6 }];

  for (let r = 1; r <= 4; r++) {
    ws.getRow(r).height = 18;
    for (let c = 1; c <= COLUNAS.length; c++)
      ws.getCell(r, c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  }
  ws.mergeCells("A1:C4");
  ws.mergeCells("D1:L4");
  const { buffer } = await carregarLogo();
  const logoId = wb.addImage({ buffer, extension: "png" });
  ws.addImage(logoId, { tl: { col: 0.1, row: 0.1 }, ext: { width: 150, height: 112 } });

  const titulo = ws.getCell("D1");
  titulo.value = `RELATÓRIO COMPLETO DE SERVIÇOS\nPeríodo: ${periodo(filtros.mes)}\n${busca(filtros)}`;
  titulo.font = { color: { argb: "FFFFFFFF" }, bold: true, size: 14 };
  titulo.alignment = { vertical: "middle", horizontal: "left", wrapText: true, indent: 1 };
  ws.getRow(1).height = 26;
  ws.getRow(2).height = 20;
  ws.getRow(3).height = 20;
  ws.getRow(4).height = 20;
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

  const bufferXlsx = await wb.xlsx.writeBuffer();
  saveAs(new Blob([bufferXlsx], { type: TIPO_EXCEL }), nomeArquivo(filtros.mes, "xlsx"));
}

export async function gerarRelatorioPdf(itens, filtros) {
  const { jsPDF } = await import("jspdf");
  const { dataUrl } = await carregarLogo();
  const pdf = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
  const largura = pdf.internal.pageSize.getWidth();
  const alturaPagina = pdf.internal.pageSize.getHeight();
  const margem = 6;
  const larguras = [17, 34, 30, 25, 18, 43, 28, 25, 43, 22];
  const cabecalhos = ["Data", "Cliente", "CPF/CNPJ", "Telefone", "CEP", "Endereço", "Bairro", "Aparelho", "Serviço / detalhe", "Valor"];
  const largurasConteudo = largura - margem * 2;
  const alturaCabecalho = 8;
  let y = 0;
  let total = 0;

  const desenharTopo = () => {
    pdf.setFillColor(21, 38, 64);
    pdf.rect(0, 0, largura, 27, "F");
    pdf.addImage(dataUrl, "PNG", margem, 1.5, 32, 24);
    pdf.setTextColor(255, 255, 255);
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(13);
    pdf.text("RELATÓRIO COMPLETO DE SERVIÇOS", 42, 10);
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(8);
    pdf.text(`Período: ${periodo(filtros.mes)}  |  ${busca(filtros)}`, 42, 17);
    pdf.setFontSize(7);
    pdf.text(`${itens.length} ${itens.length === 1 ? "serviço" : "serviços"}`, largura - margem, 23, { align: "right" });

    y = 31;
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

  if (larguras.reduce((soma, larguraColuna) => soma + larguraColuna, 0) > largurasConteudo)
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
      (Number(item.vl) / 100 || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" }),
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
  pdf.rect(margem, y, largurasConteudo, 9, "F");
  pdf.setTextColor(255, 255, 255);
  pdf.setFont("helvetica", "bold");
  pdf.setFontSize(8);
  pdf.text(`TOTAL — ${itens.length} ${itens.length === 1 ? "serviço" : "serviços"}`, margem + 2, y + 6);
  pdf.text((total / 100).toLocaleString("pt-BR", { style: "currency", currency: "BRL" }), largura - margem - 2, y + 6, { align: "right" });

  const paginas = pdf.internal.getNumberOfPages();
  for (let pagina = 1; pagina <= paginas; pagina++) {
    pdf.setPage(pagina);
    pdf.setTextColor(90, 100, 110);
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(7);
    pdf.text(`Página ${pagina} de ${paginas}`, largura - margem, alturaPagina - 4, { align: "right" });
  }
  pdf.save(nomeArquivo(filtros.mes, "pdf"));
}
