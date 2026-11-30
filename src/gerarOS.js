import { fdata } from "./utils.js";

const AZUL = "FF152640";
const AZUL_SECAO = "FF2B5B84";
const BORDA = { style: "thin", color: { argb: "FFBBBBBB" } };
const BORDAS = { top: BORDA, left: BORDA, bottom: BORDA, right: BORDA };
const TIPO_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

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

function nomeArquivo(nome, extensao) {
  const seguro = String(nome || "cliente")
    .trim()
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, "")
    .replace(/\s+/g, "_");
  return `OS_${seguro || "cliente"}.${extensao}`;
}

function montarEndereco(os) {
  return [os.rua, os.numero].filter(Boolean).join(", ");
}

export async function gerarOSExcel(os) {
  const [{ default: ExcelJS }, { saveAs }] = await Promise.all([
    import("exceljs"),
    import("file-saver"),
  ]);
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Ordem de Serviço", {
    pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws.columns = [{ width: 22 }, { width: 28 }, { width: 10 }, { width: 20 }, { width: 22 }];

  for (let r = 1; r <= 5; r++) {
    ws.getRow(r).height = 22;
    for (let c = 1; c <= 5; c++)
      ws.getCell(r, c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  }
  ws.mergeCells("A1:B5");
  ws.mergeCells("C1:E5");

  const { buffer } = await carregarLogo();
  const logoId = wb.addImage({ buffer, extension: "png" });
  ws.addImage(logoId, { tl: { col: 0.1, row: 0.15 }, ext: { width: 170, height: 128 } });

  ws.getCell("C1").value = `ORDEM DE SERVIÇO\nData: ${os.data}`;
  ws.getCell("C1").font = { color: { argb: "FFFFFFFF" }, bold: true, size: 14 };
  ws.getCell("C1").alignment = { vertical: "middle", horizontal: "right", wrapText: true };

  const secao = (linha, titulo) => {
    ws.mergeCells(`A${linha}:E${linha}`);
    const celula = ws.getCell(`A${linha}`);
    celula.value = titulo;
    celula.font = { bold: true, color: { argb: "FFFFFFFF" } };
    celula.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL_SECAO } };
    celula.alignment = { vertical: "middle", indent: 1 };
    ws.getRow(linha).height = 22;
  };

  const campo = (linha, rotulo, valor) => {
    ws.mergeCells(`B${linha}:E${linha}`);
    ws.getCell(`A${linha}`).value = rotulo;
    ws.getCell(`A${linha}`).font = { bold: true };
    ws.getCell(`A${linha}`).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEAF1F8" } };
    ws.getCell(`B${linha}`).value = valor == null ? "" : String(valor);
    for (let c = 1; c <= 5; c++) {
      ws.getCell(linha, c).border = BORDAS;
      ws.getCell(linha, c).alignment = { vertical: "middle", wrapText: true };
    }
  };

  secao(7, "1. DADOS DO CLIENTE");
  campo(8, "Nome", os.nome);
  campo(9, os.documentoTipo, os.documento);
  campo(10, "Telefone", os.telefone);
  campo(11, "CEP", os.cep);
  campo(12, "Rua / Nº", montarEndereco(os));
  campo(13, "Bairro", os.bairro);

  secao(15, "2. APARELHO E SERVIÇO");
  campo(16, "Aparelho", os.aparelho);
  campo(17, "Serviço", os.servico);
  ws.getRow(17).height = 32;

  secao(19, "3. VALOR");
  campo(20, "Valor total", Number(os.valor) || 0);
  ws.getCell("B20").numFmt = '"R$" #,##0.00';
  ws.getCell("B20").font = { bold: true, size: 12 };

  ws.mergeCells("A24:B24");
  ws.mergeCells("D24:E24");
  ws.getCell("A24").value = "______________________________\nCJ Assistência Técnica";
  ws.getCell("D24").value = "______________________________\nCliente / Corretor";
  ["A24", "D24"].forEach((endereco) => {
    ws.getCell(endereco).alignment = { horizontal: "center", wrapText: true };
  });
  ws.getRow(24).height = 36;

  const bufferXlsx = await wb.xlsx.writeBuffer();
  saveAs(new Blob([bufferXlsx], { type: TIPO_EXCEL }), nomeArquivo(os.nome, "xlsx"));
}

export async function gerarOSPdf(os) {
  const { jsPDF } = await import("jspdf");
  const { dataUrl } = await carregarLogo();
  const pdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
  const largura = pdf.internal.pageSize.getWidth();
  const margem = 14;
  const larguraConteudo = largura - margem * 2;
  let y = 64;

  pdf.setFillColor(21, 38, 64);
  pdf.rect(0, 0, largura, 58, "F");
  pdf.addImage(dataUrl, "PNG", margem, 5, 64, 48);
  pdf.setTextColor(255, 255, 255);
  pdf.setFont("helvetica", "bold");
  pdf.setFontSize(15);
  pdf.text("ORDEM DE SERVIÇO", 91, 25);
  pdf.setFont("helvetica", "normal");
  pdf.setFontSize(11);
  pdf.text(`Data: ${os.data}`, 91, 34);

  const secao = (titulo) => {
    pdf.setFillColor(43, 91, 132);
    pdf.rect(margem, y, larguraConteudo, 8, "F");
    pdf.setTextColor(255, 255, 255);
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(10);
    pdf.text(titulo, margem + 3, y + 5.5);
    y += 10;
  };

  const campo = (rotulo, valor) => {
    const xValor = margem + 39;
    const larguraValor = larguraConteudo - 39;
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(9);
    const linhas = pdf.splitTextToSize(String(valor || ""), larguraValor - 5);
    const altura = Math.max(9, linhas.length * 4.5 + 4);
    pdf.setDrawColor(187, 187, 187);
    pdf.setFillColor(234, 241, 248);
    pdf.rect(margem, y, 39, altura, "FD");
    pdf.setFillColor(255, 255, 255);
    pdf.rect(xValor, y, larguraValor, altura, "FD");
    pdf.setTextColor(20, 32, 43);
    pdf.setFont("helvetica", "bold");
    pdf.text(rotulo, margem + 2, y + 5.8);
    pdf.setFont("helvetica", "normal");
    pdf.text(linhas, xValor + 3, y + 5.8);
    y += altura;
  };

  secao("1. DADOS DO CLIENTE");
  campo("Nome", os.nome);
  campo(os.documentoTipo, os.documento);
  campo("Telefone", os.telefone);
  campo("CEP", os.cep);
  campo("Rua / Nº", montarEndereco(os));
  campo("Bairro", os.bairro);

  y += 3;
  secao("2. APARELHO E SERVIÇO");
  campo("Aparelho", os.aparelho);
  campo("Serviço", os.servico);

  y += 3;
  secao("3. VALOR");
  campo("Valor total", (Number(os.valor) || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" }));

  if (y > 252) {
    pdf.addPage();
    y = 30;
  } else {
    y += 22;
  }
  const meio = largura / 2;
  pdf.setDrawColor(80, 80, 80);
  pdf.line(margem + 2, y, meio - 8, y);
  pdf.line(meio + 8, y, largura - margem - 2, y);
  pdf.setTextColor(20, 32, 43);
  pdf.setFont("helvetica", "normal");
  pdf.setFontSize(9);
  pdf.text("CJ Assistência Técnica", (margem + meio - 6) / 2, y + 6, { align: "center" });
  pdf.text("Cliente / Corretor", (meio + 8 + largura - margem - 2) / 2, y + 6, { align: "center" });

  pdf.save(nomeArquivo(os.nome, "pdf"));
}

export function dadosOrdemServico(item, documentoTipo) {
  const aparelho = item.ap === "Outros" && item.apDetalhe ? item.apDetalhe : item.ap;
  const servico = [item.servico, item.detalhe && `(${item.detalhe})`].filter(Boolean).join(" ");

  return {
    data: fdata(item.dt),
    nome: item.nome,
    documentoTipo,
    documento: item.cpf || "",
    telefone: item.tel || "",
    cep: item.cep || "",
    rua: item.rua || "",
    numero: item.num || "",
    bairro: item.bairro || "",
    aparelho: aparelho || "",
    servico,
    valor: (Number(item.vl) || 0) / 100,
  };
}
