/**
 * MÓDULO: ResumoVendas.gs
 */

function atualizarResumoViaMenu() {
  atualizarResumoProdutos(true);
}

function atualizarResumoProdutos(mostrarAlerta = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shCad = ss.getSheetByName("Informações do Produto");
  const shResumo = ss.getSheetByName("Produtos(resumo para vendas)");
  
  if (!shCad || !shResumo) return;
  
  const dados = shCad.getDataRange().getValues();
  
  // Mapeamento (A=0, B=1, ... N=13, O=14...)
  const idxNome   = 0;  // A
  const idxId     = 1;  // B
  const idxCusto  = 13; // N
  const idxMin    = 14; // O
  const idxPix    = 15; // P
  const idxShopee = 16; // Q
  const idxML     = 17; // R
  const idxMLP    = 18; // S
  const idxMarkup = 8;  // I
  
  const out = [];
  
  for (let i = 1; i < dados.length; i++) {
    const nome = String(dados[i][idxNome] || "").trim();
    const id = String(dados[i][idxId] || "").trim();
    
    // Leva para o resumo se tiver Nome e ID, mesmo que o custo seja zero
    if (nome && id) {
      out.push([
        nome,
        id,
        Number(dados[i][idxCusto]) || 0,
        Number(dados[i][idxMin]) || 0,
        Number(dados[i][idxPix]) || 0,
        Number(dados[i][idxShopee]) || 0,
        Number(dados[i][idxML]) || 0,
        Number(dados[i][idxMLP]) || 0,
        Number(dados[i][idxMarkup]) || 0
      ]);
    }
  }

  // Limpa e escreve
  const lastRow = shResumo.getLastRow();
  if (lastRow >= 2) {
    shResumo.getRange(2, 1, lastRow, 9).clearContent();
  }

  if (out.length > 0) {
    shResumo.getRange(2, 1, out.length, out[0].length).setValues(out);
  }
  
  if (mostrarAlerta) {
    SpreadsheetApp.getUi().alert(`✅ Resumo atualizado! ${out.length} produtos disponíveis para venda.`);
  }
}