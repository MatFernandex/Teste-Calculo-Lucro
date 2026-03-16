function lancarVenda() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lancador = ss.getSheetByName("Lançador");
  const vendas = ss.getSheetByName("Vendas");
  const historico = ss.getSheetByName("Histórico");
  const produtosSheet = ss.getSheetByName("Produtos");

  // ===== PEGAR DADOS DO LANÇADOR =====
  const tipoVenda = lancador.getRange("B2").getValue();
  const status = lancador.getRange("B3").getValue();
  const dataVenda = lancador.getRange("B4").getValue() || new Date();
  const formaPagto = lancador.getRange("B5").getValue();
  const conta = lancador.getRange("B6").getValue();
  const valorVenda = lancador.getRange("B7").getValue();
  const fretePago = lancador.getRange("B8").getValue();
  const freteCobrado = lancador.getRange("B9").getValue();
  const desconto = lancador.getRange("B10").getValue();
  const valorRecebido = lancador.getRange("B11").getValue();
  const vendedor = lancador.getRange("B12").getValue();
  const comprovante = lancador.getRange("B13").getValue();
  const cliente = lancador.getRange("B14").getValue();
  const parcelas = lancador.getRange("B15").getValue();
  const observacao = lancador.getRange("B17").getValue();

  // ===== MAPA DE CUSTO POR PRODUTO =====
  const prodLast = produtosSheet.getLastRow();
const prodValues = prodLast > 1 ? produtosSheet.getRange(2, 1, prodLast - 1, 6).getValues() : [];
const custoByNome = {};

prodValues.forEach(r => {
  const nome = r[1];      // Produto agora está na coluna B
  const custo = r[5];     // Preço de Custo agora na coluna F
  if (nome) custoByNome[String(nome)] = Number(custo) || 0;
});

  // ===== PRODUTOS DO LANÇADOR =====
  const lastRow = lancador.getLastRow();
  let produtosArr = [];
  let custoTotalProdutos = 0;
  for (let i = 2; i <= lastRow; i++) {
    const produto = lancador.getRange(i, 3).getValue(); // col C
    const qtd = Number(lancador.getRange(i, 4).getValue()); // col D
    if (produto && qtd) {
      produtosArr.push(qtd + " X " + produto);
      const custoUnit = custoByNome[String(produto)] || 0;
      custoTotalProdutos += custoUnit * qtd;
    }
  }
  const produtosStr = produtosArr.join(", ");

  // ===== FUNÇÃO AUXILIAR PARA PRÓXIMO ID (corrigida) =====
  function nextIdFrom(sheet) {
    const data = sheet.getRange("B2:B" + sheet.getLastRow()).getValues();
    let maxNum = 0;
    data.forEach(r => {
      const m = String(r[0] || "").match(/ID-(\d+)/i);
      if (m) {
        const n = parseInt(m[1], 10);
        if (n > maxNum) maxNum = n;
      }
    });
    return "ID-" + (maxNum + 1);
  }

  const novoId = nextIdFrom(vendas);

  // ===== FUNÇÃO PARA ENCONTRAR PRIMEIRA LINHA VAZIA NA COLUNA DO ID =====
  function primeiraLinhaVazia(sheet, coluna) {
    const data = sheet.getRange(coluna + ":" + coluna).getValues();
    for (let i = 1; i < data.length; i++) { // começa da linha 2
      if (!data[i][0]) return i + 1;
    }
    return data.length + 1;
  }

  const linhaDestino = primeiraLinhaVazia(vendas, "B");

  // ===== LANÇAR DADOS PRESERVANDO FÓRMULAS E FORMATAÇÃO =====
  const valores = [
    {col: 2, val: novoId},
    {col: 3, val: tipoVenda},
    {col: 4, val: status},
    {col: 5, val: dataVenda},
    {col: 6, val: formaPagto},
    {col: 7, val: conta},
    {col: 8, val: cliente},
    {col: 9, val: produtosStr},
    {col: 10, val: valorVenda},
    {col: 11, val: custoTotalProdutos},
    {col: 12, val: fretePago},
    {col: 13, val: freteCobrado},
    {col: 16, val: desconto},
    {col: 18, val: valorRecebido},
    {col: 22, val: vendedor},
    {col: 23, val: Utilities.formatDate(new Date(dataVenda), Session.getScriptTimeZone(), "MM/yyyy")},
    {col: 24, val: parcelas},
    {col: 25, val: observacao},
    {col: 26, val: comprovante}
  ];

  valores.forEach(item => {
    const cell = vendas.getRange(linhaDestino, item.col);
    cell.setValue(item.val); // preserva fórmulas e formatação
  });

  

  // ===== LIMPAR LANÇADOR =====
  lancador.getRange("B2:B15").clearContent();
  lancador.getRange("B17").clearContent();
  lancador.getRange("C2:D" + lastRow).clearContent();
}
