/**
 * MÓDULO: RelatorioConsolidado.gs
 */

// ----------------------------------------------------------------------
// 1. SETUP DA ABA 
// ----------------------------------------------------------------------
function setupRelatorioConsolidado() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nomeAba = "Relatório Consolidado";
  let aba = ss.getSheetByName(nomeAba);

  if (!aba) {
    aba = ss.insertSheet(nomeAba);
  } else {
    aba.clear(); 
  }

  // --- CABEÇALHO (FILTROS) ---
  aba.getRange("A1").setValue("MÊS:").setFontWeight("bold").setHorizontalAlignment("right");
  aba.getRange("B1").setDataValidation(
    SpreadsheetApp.newDataValidation()
    .requireValueInList(['1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12'], true)
    .setAllowInvalid(false).build()
  ).setValue(new Date().getMonth() + 1).setHorizontalAlignment("center");

  aba.getRange("C1").setValue("ANO:").setFontWeight("bold").setHorizontalAlignment("right");
  aba.getRange("D1").setDataValidation(
    SpreadsheetApp.newDataValidation()
    .requireValueInList(['2024', '2025', '2026', '2027', '2028'], true)
    .setAllowInvalid(false).build()
  ).setValue(new Date().getFullYear()).setHorizontalAlignment("center");

  aba.getRange("E1").setValue(" << Selecione e clique em 'Atualizar Dados Agora' na Sidebar").setFontStyle("italic");

  // --- BLOCO A: RESUMO FINANCEIRO (A3:B10) ---
  const titulosFin = [
    ["INDICADORES GERAIS", ""],
    ["Faturamento Bruto", 0],
    ["(-) Custos Produção", 0],
    ["(-) Taxas Totais", 0],
    ["(=) LUCRO LÍQUIDO", 0],
    ["Margem Líquida %", 0],
    ["Markup Real Médio %", 0],
    ["Ticket Médio", 0]
  ];
  aba.getRange("A3:B10").setValues(titulosFin);
  aba.getRange("A3:B3").setFontWeight("bold").setBackground("#d9ead3");
  aba.getRange("A7").setFontWeight("bold");
  aba.getRange("B4:B5").setNumberFormat("R$ #,##0.00");
  aba.getRange("B6").setNumberFormat("R$ #,##0.00");
  aba.getRange("B7").setNumberFormat("R$ #,##0.00"); 
  aba.getRange("B8:B9").setNumberFormat("0.00%");
  aba.getRange("B10").setNumberFormat("R$ #,##0.00");

  // --- BLOCO B: CANAIS DE VENDA (D3:F3) ---
  aba.getRange("D3").setValue("POR PLATAFORMA").setFontWeight("bold").setBackground("#cfe2f3");
  aba.getRange("D4:F4").setValues([["Plataforma", "Pedidos", "Faturamento"]]).setFontWeight("bold");
  aba.getRange("F5:F10").setNumberFormat("R$ #,##0.00");

  // --- BLOCO C: FORMAS DE PAGAMENTO (H3:J3) ---
  aba.getRange("H3").setValue("FORMAS DE PAGAMENTO").setFontWeight("bold").setBackground("#f4cccc");
  aba.getRange("H4:J4").setValues([["Método", "Qtd", "Taxas Pagas (R$)"]]).setFontWeight("bold");
  aba.getRange("J5:J20").setNumberFormat("R$ #,##0.00");

  // --- BLOCO D: TOP PRODUTOS (L3:N3) ---
  aba.getRange("L3").setValue("TOP 10 PRODUTOS (Por Lucro)").setFontWeight("bold").setBackground("#fff2cc");
  aba.getRange("L4:N4").setValues([["Produto", "Qtd", "Lucro Gerado"]]).setFontWeight("bold");
  aba.getRange("N5:N15").setNumberFormat("R$ #,##0.00");

  // Ajustes de Largura
  aba.setColumnWidth(1, 160);
  aba.setColumnWidth(3, 20);
  aba.setColumnWidth(7, 20);
  aba.setColumnWidth(11, 20);

  SpreadsheetApp.getUi().alert("✅ Aba 'Relatório Consolidado' resetada com sucesso!");
}


// ----------------------------------------------------------------------
// 2. FUNÇÃO CÉREBRO 
// ----------------------------------------------------------------------
function atualizarDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaDash = ss.getSheetByName("Relatório Consolidado");
  const abaVendas = ss.getSheetByName("Relatório de venda");

  if (!abaDash || !abaVendas) {
    SpreadsheetApp.getUi().alert("❌ Abas não encontradas.");
    return;
  }

  // 1. Ler Filtros
  const mesFiltro = abaDash.getRange("B1").getValue();
  const anoFiltro = abaDash.getRange("D1").getValue();
  
  if (!mesFiltro || !anoFiltro) {
    SpreadsheetApp.getUi().alert("⚠️ Selecione Mês e Ano nas células B1 e D1.");
    return;
  }

  // 2. Ler Dados de Vendas
  const dados = abaVendas.getDataRange().getValues();
  
  // --- MAPA DE ÍNDICES (Baseado no seu RelatorioVendas.gs atual) ---
  // A=0(Data), B=1(Plat), C=2(Pag), D=3(Qtd), E=4(Prod), G=6(Custo), J=9(Taxas), K=10(Total), L=11(Lucro)
  
  let faturamento = 0;
  let custoProd = 0;
  let taxasTotais = 0;
  let lucroLiq = 0;
  let qtdPedidos = 0;

  const mapPlat = {};
  const mapPag = {}; 
  const mapProd = {};

  // Começa do 1 (pula cabeçalho)
  for (let i = 1; i < dados.length; i++) {
    const row = dados[i];
    const data = new Date(row[0]);

    if (isNaN(data.getTime())) continue; 

    // Filtro de Data
    if ((data.getMonth() + 1) == mesFiltro && data.getFullYear() == anoFiltro) {

      const vTotal = Number(row[10]) || 0; // Col K (Valor Total)
      const vCusto = Number(row[6]) || 0;  // Col G (Custo Total)
      const vTaxas = Number(row[9]) || 0;  // Col J (Taxas Totais)
      const vLucro = Number(row[11]) || 0; // Col L (Lucro Liquido)
      const vQtd   = Number(row[3]) || 0;  // Col D (Qtd)
      
      const plat   = String(row[1]).trim();
      const pag    = String(row[2]).trim();
      const prod   = String(row[4]).trim();

      // Acumuladores Gerais
      faturamento += vTotal;
      custoProd += vCusto;
      taxasTotais += vTaxas;
      lucroLiq += vLucro;
      qtdPedidos++;

      // Por Plataforma
      if (!mapPlat[plat]) mapPlat[plat] = { qtd: 0, fat: 0 };
      mapPlat[plat].qtd++;
      mapPlat[plat].fat += vTotal;

      // Por Pagamento
      if (!mapPag[pag]) mapPag[pag] = { qtd: 0, taxas: 0 };
      mapPag[pag].qtd++;
      mapPag[pag].taxas += vTaxas;

      // Por Produto
      if (!mapProd[prod]) mapProd[prod] = { qtd: 0, lucro: 0 };
      mapProd[prod].qtd += vQtd;
      mapProd[prod].lucro += vLucro;
    }
  }

  // 3. Escrever Bloco A (Resumo)
  const margemMedia = faturamento > 0 ? (lucroLiq / faturamento) : 0;
  const markupMedio = custoProd > 0 ? (lucroLiq / custoProd) : 0;
  const ticketMedio = qtdPedidos > 0 ? (faturamento / qtdPedidos) : 0;

  const valoresA = [
    [faturamento],
    [custoProd],
    [taxasTotais],
    [lucroLiq],
    [margemMedia],
    [markupMedio],
    [ticketMedio]
  ];
  abaDash.getRange("B4:B10").setValues(valoresA);


  // 4. Escrever Bloco B (Plataformas)
  abaDash.getRange("D5:F15").clearContent();
  const arrPlat = Object.keys(mapPlat).map(k => [k, mapPlat[k].qtd, mapPlat[k].fat]);
  arrPlat.sort((a, b) => b[2] - a[2]); // Ordena por faturamento
  if (arrPlat.length > 0) {
    abaDash.getRange(5, 4, arrPlat.length, 3).setValues(arrPlat);
  }

  // 5. Escrever Bloco C (Pagamento)
  abaDash.getRange("H5:J25").clearContent();
  const arrPag = Object.keys(mapPag).map(k => [k, mapPag[k].qtd, mapPag[k].taxas]);
  arrPag.sort((a, b) => b[2] - a[2]); // Ordena por Taxas Pagas
  if (arrPag.length > 0) {
    abaDash.getRange(5, 8, arrPag.length, 3).setValues(arrPag);
  }

  // 6. Escrever Bloco D (Top Produtos)
  abaDash.getRange("L5:N25").clearContent();
  const arrProd = Object.keys(mapProd).map(k => [k, mapProd[k].qtd, mapProd[k].lucro]);
  arrProd.sort((a, b) => b[2] - a[2]); // Ordena por Lucro
  const top10 = arrProd.slice(0, 10);
  if (top10.length > 0) {
    abaDash.getRange(5, 12, top10.length, 3).setValues(top10);
  }

  abaDash.getRange("E1").setValue(`✅ Atualizado em ${new Date().toLocaleTimeString()}`);
  SpreadsheetApp.getActiveSpreadsheet().toast("Dados consolidados com sucesso!", "Dashboard Atualizado");
}