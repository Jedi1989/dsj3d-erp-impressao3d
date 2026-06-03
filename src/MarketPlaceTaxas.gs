// ======================================================================
//   MÓDULO: MarketPlaceTaxas.gs
//   Aba: "MarketPlace-Taxas"
//   Leitura centralizada das taxas do marketplace (Shopee / Mercado Livre)
// ======================================================================

function parseNumberBR_(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return v;

  // Se veio como texto tipo "R$ 4,00" ou "6,25"
  let s = String(v).trim();

  // remove moeda e espaços
  s = s.replace(/R\$\s?/gi, "");
  // remove separador de milhar
  s = s.replace(/\./g, "");
  // troca vírgula decimal por ponto
  s = s.replace(/,/g, ".");

  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function pctToFrac(v) {
  const n = parseNumberBR_(v);
  if (!n || isNaN(n)) return 0;
  // se veio 14 (ou 14,00) vira 0,14
  // se veio 0,14 mantém 0,14
  return n > 1 ? n / 100 : n;
}

function getAbaMarketplace_(ss) {
  return ss.getSheetByName('MarketPlace-Taxas');
}

function getTaxasMarketplace_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getAbaMarketplace_(ss);
  if (!sh) throw new Error("Aba 'MarketPlace-Taxas' não encontrada.");

  // SHOPEE (labels em A, valores em B)
  const shopee = {
    comissao:    pctToFrac(sh.getRange('B2').getValue()), // Comissão Padrão-%
    freteGratis: pctToFrac(sh.getRange('B3').getValue()), // Taxa Programa Frete Gratis-%
    transacao:   pctToFrac(sh.getRange('B4').getValue()), // Taxa Transação-%
    fixoPorItem: parseNumberBR_(sh.getRange('B5').getValue()), // Taxa Fixa por Item-R$
    ads:         pctToFrac(sh.getRange('B6').getValue()), // ADS-%
    outrosOper:  pctToFrac(sh.getRange('B7').getValue())  // Outros Custos Operacionais-%
  };

  // MERCADO LIVRE (labels em C, valores em D)
  const meli = {
    comissaoClassico: pctToFrac(sh.getRange('D2').getValue()), // Comissão Padrão (Clássico)-%
    comissaoPremium:  pctToFrac(sh.getRange('D3').getValue()), // Comissão Padrão (Premium)-%

    fixoAte29:    parseNumberBR_(sh.getRange('D4').getValue()), // Fixo até R$29,00
    fixo29a50:    parseNumberBR_(sh.getRange('D5').getValue()), // Fixo entre R$29,00 e R$50,00
    fixo50a79:    parseNumberBR_(sh.getRange('D6').getValue()), // Fixo entre R$50,00 e R$79,00
    freteSub79p:  pctToFrac(sh.getRange('D7').getValue()),      // Frete Subsidiado >R$79,00-%

    ads:         pctToFrac(sh.getRange('D8').getValue()), // ADS-%
    outrosOper:  pctToFrac(sh.getRange('D9').getValue())  // Outros Custos Operacionais-%
  };

  return { shopee, meli };
}
