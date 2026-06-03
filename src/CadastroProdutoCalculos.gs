/**
 * MÓDULO: CadastroProdutoCalculos.gs
 */

// --- ÍNDICES ---
const IDX = {
  TEMPO: 8,      // H
  MARGEM_ALVO: 9,// I
  TAXA_EXTRA: 10,// J
  CUSTO_FIL: 11, // K
  FIXO: 12,      // L
  MANUT: 13,     // M
  TOTAL: 14,     // N (Custo de Produção Puro)
  MINIMO: 15,    // O (Venda Direta - Cartão)
  PIX: 16,       // P (Venda Direta - PIX)
  SHOPEE: 17,    // Q
  ML: 18,        // R
  MLP: 19        // S
};

// --- HELPERS ---
function round2_(n) { return Math.round((Number(n) || 0) * 100) / 100; }

function pctToFrac(v) {
  if (v === "" || v === null || v === undefined) return 0;
  if (typeof v === 'number') return (v > 1) ? v / 100 : v; 
  let s = String(v).trim().replace(",", ".");
  if (s.includes("%")) { s = s.replace("%", ""); return parseFloat(s) / 100; }
  const n = parseFloat(s);
  return isNaN(n) ? 0 : (n > 1 ? n / 100 : n);
}

function parseMoney_(v) {
  if (typeof v === 'number') return v;
  if (!v) return 0;
  let s = String(v).replace(/R\$/gi, "").replace(/\./g, "").replace(/,/g, ".").trim();
  return parseFloat(s) || 0;
}

// ======================================================
// 1. CÁLCULO DE MANUTENÇÃO
// ======================================================
function handleCalculoManutencao(aba, linha) {
  const ss = aba.getParent();
  const tempoInput = Number(aba.getRange(linha, IDX.TEMPO).getValue());
  const abaManut = ss.getSheetByName('Manutenção/Amortização');
  const abaConfigAdd = ss.getSheetByName('Configurações Adicionais');

  let custoManut = 0;
  
  if (tempoInput > 0 && abaManut) {
    const taxaHoraRaw = abaManut.getRange('D1').getValue();
    let taxaHora = (typeof taxaHoraRaw === 'number') ? taxaHoraRaw : 
                   parseFloat(String(taxaHoraRaw).replace("R$", "").replace(/\s/g, "").replace(".", "").replace(",", "."));

    let unidade = "HORAS DECIMAIS";
    if (abaConfigAdd) {
       const val = abaConfigAdd.getRange('C2').getValue();
       if (val) unidade = String(val).trim().toUpperCase();
    }

    if (!isNaN(taxaHora) && taxaHora > 0) {
      let tempoCalculado = (unidade === 'MINUTOS') ? tempoInput / 60 : tempoInput;
      custoManut = round2_(tempoCalculado * taxaHora);
    }
  }
  
  aba.getRange(linha, IDX.MANUT).setValue(custoManut || 0);
  handleCustoFixoETotal(aba, linha);
}

// ======================================================
// 2. CUSTO TOTAL
// ======================================================
function handleCustoFixoETotal(aba, linha) {
  const ss = aba.getParent();
  const abaCustoFixo = ss.getSheetByName('Custo Fixo');
  let custoFixoGlobal = 0;
  
  if(abaCustoFixo) {
     const val = abaCustoFixo.getRange('C1').getValue();
     custoFixoGlobal = parseMoney_(val);
  }
  aba.getRange(linha, IDX.FIXO).setValue(custoFixoGlobal > 0 ? round2_(custoFixoGlobal) : 0);

  const custoFilamento = Number(aba.getRange(linha, IDX.CUSTO_FIL).getValue()) || 0;
  const custoManut     = Number(aba.getRange(linha, IDX.MANUT).getValue()) || 0;
  
  let custoExtra = 0;
  const temExtra = String(aba.getRange(linha, IDX.TAXA_EXTRA).getValue()).trim().toUpperCase();
  if (temExtra === 'SIM') {
    const abaTaxas = ss.getSheetByName('Taxas e Formas de Pagamento');
    if (abaTaxas) custoExtra = parseMoney_(abaTaxas.getRange('C17').getValue());
  }

  const total = custoFilamento + custoManut + custoFixoGlobal + custoExtra;
  aba.getRange(linha, IDX.TOTAL).setValue(round2_(total));

  handleValorMinimoVenda(aba, linha);
}

// ======================================================
// 3. PRECIFICAÇÃO SIMPLIFICADA E INDEPENDENTE
// ======================================================
function handleValorMinimoVenda(aba, linha) {
  const custoTotal = Number(aba.getRange(linha, IDX.TOTAL).getValue());
  
  if (!custoTotal || custoTotal <= 0) {
    const backupFilamento = Number(aba.getRange(linha, IDX.CUSTO_FIL).getValue());
    if (backupFilamento > 0) {
        handleCustoFixoETotal(aba, linha);
        return; 
    }
    return;
  }

  const ss = aba.getParent();
  const abaTaxas = ss.getSheetByName('Taxas e Formas de Pagamento');
  if (!abaTaxas) return;

  // --- LEITURA DE PARÂMETROS ---
  const margemAlvo = pctToFrac(aba.getRange(linha, IDX.MARGEM_ALVO).getValue());
  
  const taxaAdmin     = pctToFrac(abaTaxas.getRange('C18').getValue()); // Taxa Maquininha
  const imposto       = pctToFrac(abaTaxas.getRange('C16').getValue()); // Simples Nacional
  const taxaValidacao = pctToFrac(abaTaxas.getRange('C19').getValue()); // Desperdício/Validação
  const descontoPixCell = pctToFrac(abaTaxas.getRange('C15').getValue()); // Desconto Opcional

  // 1. DEFINE O CUSTO BASE (Com a Taxa de Validação Somada)
  const custoBase = custoTotal * (1 + taxaValidacao);

  const taxasMkt = getTaxasMarketplace_(ss);

  // =================================================================
  // A. PREÇO PIX (LIMPO E INDEPENDENTE)
  // Lógica: Custo Base + Imposto + Margem. Sem taxas de cartão.
  // =================================================================
  
  // Taxas variáveis do PIX: Apenas o Imposto (Simples)
  const taxasVarPix = imposto; 
  
  // Calcula o preço ideal para bater a meta (ex: 30%) no PIX
  const precoPixIdeal = encontrarPrecoIdeal(custoBase, margemAlvo, taxasVarPix, (p) => 0);
  
  // Aplica o desconto manual da Célula C15 (Se houver)
  // Se C15 for 0, o preço fica intacto. Se for 5%, desconta do lucro.
  const precoPixFinal = precoPixIdeal * (1 - descontoPixCell);
  
  aba.getRange(linha, IDX.PIX).setValue(round2_(precoPixFinal));


  // =================================================================
  // B. PREÇO CARTÃO (INDEPENDENTE)
  // Lógica: Custo Base + Imposto + Taxa Maquininha + Margem.
  // =================================================================
  const taxasVarCartao = imposto + taxaAdmin;
  const precoCartao = encontrarPrecoIdeal(custoBase, margemAlvo, taxasVarCartao, (p) => 0);
  
  aba.getRange(linha, IDX.MINIMO).setValue(round2_(precoCartao));


  // =================================================================
  // C. SHOPEE (MARKETPLACE)
  // =================================================================
  const taxasShopeePerc = taxasMkt.shopee.comissao + taxasMkt.shopee.freteGratis + 
                          taxasMkt.shopee.transacao + taxasMkt.shopee.ads + 
                          taxasMkt.shopee.outrosOper + imposto;
  const fixoShopee = taxasMkt.shopee.fixoPorItem || 0;

  const precoShopee = encontrarPrecoIdeal(custoBase, margemAlvo, taxasShopeePerc, (p) => fixoShopee);
  aba.getRange(linha, IDX.SHOPEE).setValue(precoShopee);


  // =================================================================
  // D. MERCADO LIVRE (CLÁSSICO E PREMIUM)
  // =================================================================
  const getFixoML = (preco) => {
    let fixo = 0;
    if (preco < 29.01) fixo = taxasMkt.meli.fixoAte29;
    else if (preco < 50.01) fixo = taxasMkt.meli.fixo29a50;
    else if (preco < 79) fixo = taxasMkt.meli.fixo50a79;
    return fixo;
  };

  const getExtraPercML = (preco) => {
    return (preco >= 79) ? taxasMkt.meli.freteSub79p : 0;
  };

  // ML Clássico
  const taxasMLClassicoBase = taxasMkt.meli.comissaoClassico + taxasMkt.meli.ads + 
                              taxasMkt.meli.outrosOper + imposto;
  const precoML = encontrarPrecoIdeal(custoBase, margemAlvo, taxasMLClassicoBase, getFixoML, getExtraPercML);
  aba.getRange(linha, IDX.ML).setValue(precoML);

  // ML Premium
  const taxasMLPremiumBase = taxasMkt.meli.comissaoPremium + taxasMkt.meli.ads + 
                             taxasMkt.meli.outrosOper + imposto;
  const precoMLP = encontrarPrecoIdeal(custoBase, margemAlvo, taxasMLPremiumBase, getFixoML, getExtraPercML);
  aba.getRange(linha, IDX.MLP).setValue(precoMLP);
}

/**
 * MOTOR DE CÁLCULO (GOAL SEEK)
 * Descobre o preço de venda para que a Margem de Lucro seja exata.
 */
function encontrarPrecoIdeal(custoProducao, margemAlvo, taxasPercentuaisFixas, getTaxaFixaFunc, getTaxaExtraPercFunc) {
  let precoAtual = custoProducao * 1.5; 
  
  for (let i = 0; i < 25; i++) {
    const taxaFixaDinheiro = getTaxaFixaFunc(precoAtual); 
    const taxaExtraPerc = getTaxaExtraPercFunc ? getTaxaExtraPercFunc(precoAtual) : 0;
    const totalPorcentagem = taxasPercentuaisFixas + taxaExtraPerc;

    const divisor = 1 - totalPorcentagem - margemAlvo;

    if (divisor <= 0.05) return custoProducao * 10;

    const novoPrecoCalculado = (custoProducao + taxaFixaDinheiro) / divisor;

    if (Math.abs(novoPrecoCalculado - precoAtual) < 0.01) {
      return round2_(novoPrecoCalculado);
    }
    precoAtual = novoPrecoCalculado;
  }
  return round2_(precoAtual);
}

// --- LEITURA DE TAXAS  ---
function getTaxasMarketplace_(ss) {
  const sh = ss.getSheetByName('MarketPlace-Taxas');
  if (!sh) return { shopee: {}, meli: {} };
  
  const pct = (r) => pctToFrac(sh.getRange(r).getValue());
  const money = (r) => parseMoney_(sh.getRange(r).getValue());

  return {
    shopee: {
      comissao: pct('B2'), freteGratis: pct('B3'), transacao: pct('B4'),
      fixoPorItem: money('B5'), ads: pct('B6'), outrosOper: pct('B7')
    },
    meli: {
      comissaoClassico: pct('D2'), comissaoPremium: pct('D3'),
      fixoAte29: money('D4'), fixo29a50: money('D5'), fixo50a79: money('D6'),
      freteSub79p: pct('D7'), ads: pct('D8'), outrosOper: pct('D9')
    }
  };
}