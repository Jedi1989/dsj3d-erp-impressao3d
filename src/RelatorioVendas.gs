/**
 * MÓDULO: RelatorioVendas.gs
 */

function handleRelatorioVendas_onEdit(aba, linha, coluna) {
  // --- CONFIGURAÇÃO DE COLUNAS ---
  const C_DATA    = 1;  // A
  const C_PLAT    = 2;  // B
  const C_FORMA   = 3;  // C
  const C_QTD     = 4;  // D
  const C_PROD    = 5;  // E
  const C_ID      = 6;  // F
  const C_CUSTO   = 7;  // G
  const C_MARKUP  = 8;  // H
  const C_RES_INI = 9;  // I
  
  if (linha < 2) return;

  // 1. DATA
  if (coluna === C_DATA) {
    const data = aba.getRange(linha, C_DATA).getValue();
    if (!data) {
       aba.getRange(linha, C_PLAT, 1, 15).clearContent().clearDataValidations();
       return;
    }
    // Verifica se é data válida
    if (Object.prototype.toString.call(data) === "[object Date]" && !isNaN(data.getTime())) {
      const regra = SpreadsheetApp.newDataValidation()
        .requireValueInList(["Venda Direta", "Shopee", "Mercado Livre"], true)
        .setAllowInvalid(false)
        .build();
      aba.getRange(linha, C_PLAT).setDataValidation(regra);
    } else {
      SpreadsheetApp.getUi().alert('❌ Data Inválida! Digite uma data correta (ex: 01/01/2024).');
      aba.getRange(linha, C_DATA).clearContent();
    }
    return;
  }

  // 2. PLATAFORMA
  if (coluna === C_PLAT) {
    const plat = String(aba.getRange(linha, C_PLAT).getValue()).trim();
    
    // Limpa a forma de pagamento e resultados anteriores para evitar mistura
    aba.getRange(linha, C_FORMA).clearContent().clearDataValidations();
    aba.getRange(linha, C_RES_INI, 1, 6).clearContent(); 

    if (plat) {
      let formas = [];
      let autoSelecionar = null; // Variável para guardar o auto-preenchimento

      if (plat === "Venda Direta") {
        formas = obterNomesTaxasDoSistema(aba.getParent());
        if (formas.length === 0) formas.push("PIX", "Cartão de Débito", "Cartão De Crédito- 1x");
      } 
      else if (plat === "Shopee") {
        formas.push("Shopee");
        autoSelecionar = "Shopee"; // <--- GATILHO AUTOMÁTICO
      }
      else if (plat === "Mercado Livre") {
        formas = ["Clássico", "Premium"];
      }
      
      // Cria o Dropdown
      const regra = SpreadsheetApp.newDataValidation().requireValueInList(formas, true).setAllowInvalid(false).build();
      const celulaForma = aba.getRange(linha, C_FORMA);
      celulaForma.setDataValidation(regra);

      // Se tiver algo para auto-selecionar (Shopee), preenche agora
      if (autoSelecionar) {
        celulaForma.setValue(autoSelecionar);
      }
    }
    
    tentarCalcular(aba, linha);
    return;
  }

  // 3. GATILHOS DE CÁLCULO
  if (coluna === C_FORMA || coluna === C_PROD) {
    tentarCalcular(aba, linha);
    return;
  }
  
  // 4. QUANTIDADE (VALIDA ESTOQUE)
  if (coluna === C_QTD) {
    const qtd = Number(aba.getRange(linha, C_QTD).getValue());
    
    if (qtd > 0) {
      // Cria Dropdown de produtos baseado no estoque
      const mapa = gerarMapaEstoqueReal(aba.getParent());
      // Filtra apenas produtos que tenham quantidade suficiente
      const validos = Object.keys(mapa).filter(nome => mapa[nome] >= qtd).sort();
      
      if (validos.length === 0) {
        SpreadsheetApp.getUi().alert(`⚠️ Estoque Insuficiente!\nNão há nenhum produto pronto com ${qtd} unidades.`);
        aba.getRange(linha, C_QTD).clearContent();
        return;
      }
      
      const regra = SpreadsheetApp.newDataValidation().requireValueInList(validos, true).setAllowInvalid(false).build();
      aba.getRange(linha, C_PROD).setDataValidation(regra);
      
      // Tenta calcular caso já tenha produto selecionado 
      tentarCalcular(aba, linha);
    }
    return;
  }
}

// --- FUNÇÃO CENTRAL DE CÁLCULO (Espelho Exato do Cadastro) ---
function tentarCalcular(aba, linha) {
  const nomeProd = String(aba.getRange(linha, 5).getValue()).trim(); // Col E
  const qtd      = Number(aba.getRange(linha, 4).getValue());        // Col D
  const plat     = String(aba.getRange(linha, 2).getValue()).trim(); // Col B
  const forma    = String(aba.getRange(linha, 3).getValue()).trim(); // Col C

  if (!nomeProd || !qtd || qtd <= 0 || !plat || !forma) return;

  const ss = aba.getParent();
  const abaResumo = ss.getSheetByName('Produtos(resumo para vendas)');
  if (!abaResumo) return;

  // 1. Busca Produto
  const dados = abaResumo.getDataRange().getValues();
  let produto = null;
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim() === nomeProd) {
      produto = dados[i];
      break;
    }
  }
  if (!produto) return;

  // 2. Dados Básicos
  const id = produto[1];
  const custoUniPuro = parseFloat(produto[2]) || 0;
  const markupAlvo = parseFloat(produto[8]) || 0;

  // 3. Taxa de Validação (Desperdício)
  const abaTaxas = ss.getSheetByName('Taxas e Formas de Pagamento');
  let taxaValidacao = 0;
  if(abaTaxas) {
      taxaValidacao = converterParaDecimal(abaTaxas.getRange('C19').getValue());
  }
  const custoUnitarioReal = custoUniPuro * (1 + taxaValidacao);

  // Preenche Colunas F, G, H
  aba.getRange(linha, 6).setValue(id);
  aba.getRange(linha, 7).setValue(custoUnitarioReal * qtd); // Multiplica Custo x Qtd
  aba.getRange(linha, 8).setValue(markupAlvo);

  // 4. Define Preço Unitário de Venda
  let precoUnitario = 0;
  if (plat === "Shopee") {
    precoUnitario = parseFloat(produto[5]);
  } else if (plat === "Mercado Livre") {
    precoUnitario = (forma === "Premium") ? parseFloat(produto[7]) : parseFloat(produto[6]);
  } else if (plat === "Venda Direta") {
    const formaNorm = forma.toUpperCase();
    if (formaNorm.includes("PIX") || formaNorm.includes("DINHEIRO")) {
      precoUnitario = parseFloat(produto[4]);
    } else {
      precoUnitario = parseFloat(produto[3]);
    }
  }

  // =================================================================
  // 5. CÁLCULO DAS TAXAS (LÓGICA IDÊNTICA AO CADASTRO)
  // =================================================================
  const abaMkt = ss.getSheetByName('MarketPlace-Taxas'); 
  const imposto = 0.08; // Simples Nacional
  
  let taxaPlataforma = 0;
  let custoFixoVenda = 0;

  if (plat === "Shopee" && abaMkt) {
    // Índices baseados no arquivo Cadastro
    const comissao    = converterParaDecimal(abaMkt.getRange("B2").getValue());
    const freteGratis = converterParaDecimal(abaMkt.getRange("B3").getValue());
    const transacao   = converterParaDecimal(abaMkt.getRange("B4").getValue());
    const ads         = converterParaDecimal(abaMkt.getRange("B6").getValue());
    const outros      = converterParaDecimal(abaMkt.getRange("B7").getValue());
    
    // Soma tudo igual ao Cadastro
    taxaPlataforma = comissao + freteGratis + transacao + ads + outros;
    
    // Fixo Shopee (B5)
    custoFixoVenda = converterParaDecimal(abaMkt.getRange("B5").getValue());
  } 
  else if (plat === "Mercado Livre" && abaMkt) {
    // Lê configs do ML
    const comissaoClassico = converterParaDecimal(abaMkt.getRange("D2").getValue());
    const comissaoPremium  = converterParaDecimal(abaMkt.getRange("D3").getValue());
    const ads              = converterParaDecimal(abaMkt.getRange("D8").getValue());
    const outros           = converterParaDecimal(abaMkt.getRange("D9").getValue());
    
    // Define a comissão base
    const baseComissao = (forma === "Premium") ? comissaoPremium : comissaoClassico;
    
    // Soma ADS e Outros
    taxaPlataforma = baseComissao + ads + outros;

    // --- Lógica do Fixo ML ---
    const fixoAte29 = converterParaDecimal(abaMkt.getRange("D4").getValue());
    const fixo29a50 = converterParaDecimal(abaMkt.getRange("D5").getValue());
    const fixo50a79 = converterParaDecimal(abaMkt.getRange("D6").getValue());
    const frete79   = converterParaDecimal(abaMkt.getRange("D7").getValue()); // 10%

    let fixoML = 0;
    // Regra de Custo Fixo
    if (precoUnitario < 29.01) fixoML = fixoAte29;
    else if (precoUnitario < 50.01) fixoML = fixo29a50;
    else if (precoUnitario < 79) fixoML = fixo50a79;
    
    custoFixoVenda = fixoML;

    // Regra de Frete > 79 (Taxa Extra % igual ao Cadastro)
    if (precoUnitario >= 79) {
      taxaPlataforma += frete79;
    }
  } 
  else if (plat === "Venda Direta") {
    taxaPlataforma = buscarTaxaCartaoEspecifica(ss, forma);
  }

  // =================================================================

  // 6. Resultados Finais
  const valorTotalVenda = precoUnitario * qtd;
  const custoTotalVenda = custoUnitarioReal * qtd;
  
  // Taxas Totais = (% sobre venda) + (Fixos x Qtd)
  // Nota: O imposto entra somado à taxa da plataforma
  const valorTaxas = (valorTotalVenda * (imposto + taxaPlataforma)) + (custoFixoVenda * qtd);
  
  const lucroLiquido = valorTotalVenda - custoTotalVenda - valorTaxas;

  let markupReal = 0;
  let margemReal = 0;
  if (custoTotalVenda > 0) markupReal = lucroLiquido / custoTotalVenda;
  if (valorTotalVenda > 0) margemReal = lucroLiquido / valorTotalVenda;

  aba.getRange(linha, 9).setValue(precoUnitario);
  aba.getRange(linha, 10).setValue(valorTaxas);
  aba.getRange(linha, 11).setValue(valorTotalVenda);
  aba.getRange(linha, 12).setValue(lucroLiquido);
  aba.getRange(linha, 13).setValue(markupReal).setNumberFormat("0.00%");
  aba.getRange(linha, 14).setValue(margemReal).setNumberFormat("0.00%");
}

// --- HELPER: Busca taxa da maquininha ---
function buscarTaxaCartaoEspecifica(ss, nomeForma) {
  const abaTaxas = ss.getSheetByName('Taxas e Formas de Pagamento');
  if (!abaTaxas) return 0;
  
  // Limpa o nome vindo do Dropdown: Tira espaços, traços e deixa maiúsculo
  const nomeAlvo = nomeForma.toUpperCase().replace(/[^A-Z0-9]/g, ""); 
  
  const dados = abaTaxas.getRange("A2:C15").getValues();
  
  // Varre a tabela procurando o GÊMEO IDÊNTICO
  for (let i = 0; i < dados.length; i++) {
    const nomeNaAba = String(dados[i][0]).toUpperCase().replace(/[^A-Z0-9]/g, "");
    
    // Compara se são EXATAMENTE iguais
    if (nomeNaAba === nomeAlvo && nomeNaAba.length > 0) {
      return converterParaDecimal(dados[i][2]);
    }
  }

  return 0; 
}

// --- HELPER: Pega lista de nomes para o Dropdown ---
function obterNomesTaxasDoSistema(ss) {
  const abaTaxas = ss.getSheetByName('Taxas e Formas de Pagamento');
  if (!abaTaxas) return [];
  
  const dados = abaTaxas.getRange("A2:A15").getValues();
  const lista = ["PIX"]; // Pix sempre existe
  
  for (let i = 0; i < dados.length; i++) {
    const nome = String(dados[i][0]).trim();
    if (nome && nome !== "PIX") {
      lista.push(nome);
    }
  }
  return lista;
}

// --- HELPER: Converte percentual texto/número ---
function converterParaDecimal(v) {
  if (typeof v === 'number') return v;
  if (!v) return 0;
  let s = String(v).replace("%", "").replace(",", ".").trim();
  let n = parseFloat(s);
  return isNaN(n) ? 0 : (n > 1 ? n / 100 : n);
}

// --- HELPER: Valida data ---
function isValidDate(d) {
  if (Object.prototype.toString.call(d) === "[object Date]") {
    return !isNaN(d.getTime());
  }
  return false;
}

// --- HELPER: Mapa de Estoque ---
function gerarMapaEstoqueReal(ss) {
  const mapa = {};
  const abaProd = ss.getSheetByName('Peças Produzidas');
  if (abaProd) {
    const dados = abaProd.getDataRange().getValues();
    for (let i=1; i<dados.length; i++) {
      const nome=String(dados[i][1]).trim(); 
      const qtd=Number(dados[i][0]);
      if(nome && qtd>0) {
         mapa[nome] = (mapa[nome] || 0) + qtd;
      }
    }
  }
  return mapa;
}