/**
 * MÓDULO: Master_onEdit.gs
 */

var travaOnEdit = false;

function onEdit(e) {
  if (!e) return;
  if (travaOnEdit) return;
  travaOnEdit = true;

  try {
    const aba = e.source.getActiveSheet();
    const nomeAba = aba.getName();
    const linha = e.range.getRow();
    const coluna = e.range.getColumn();

    // ======================================================
    // 1. GATILHO GLOBAL: CUSTO FIXO (ABA INTEIRA)
    // ======================================================
    if (nomeAba === 'Custo Fixo') {
      // Remove a trava de coluna. Qualquer edição aqui dispara o recálculo.
      if (linha >= 1) { 
        e.source.toast("Detectada alteração no Custo Fixo. Atualizando produtos...", "🔄 Recalculando");
        recalcularTodosValoresMinimos();
      }
      return;
    }

    // ======================================================
    // 2. GATILHO GLOBAL: MANUTENÇÃO (ABA INTEIRA)
    // ======================================================
    if (nomeAba === 'Manutenção/Amortização') {
      // Remove a trava de coluna. Qualquer edição aqui dispara o recálculo.
      if (linha >= 1) {
        e.source.toast("Detectada alteração na Manutenção. Atualizando produtos...", "🔄 Recalculando");
        recalcularTodosValoresMinimos();
      }
      return;
    }

    // ======================================================
    // 3. TAXAS E FORMAS DE PAGAMENTO
    // ======================================================
    if (nomeAba === 'Taxas e Formas de Pagamento') {
      // Mantem nas colunas de valores (C) para evitar disparos ao editar textos explicativos
      if (coluna === 3 && linha >= 2 && linha <= 25) {
        e.source.toast("Atualizando taxas de pagamento...", "💳 Taxas");
        recalcularTodosValoresMinimos();
      }
      return;
    }

    // ======================================================
    // 4. MARKETPLACE - TAXAS
    // ======================================================
    if (nomeAba === 'MarketPlace-Taxas') {
      if (typeof handleOnEditMarketPlaceTaxas_ === "function") {
        handleOnEditMarketPlaceTaxas_(e);
      } else {
        recalcularTodosValoresMinimos();
      }
      return;
    }

    // ======================================================
    // 5. INFORMAÇÕES DO PRODUTO (Edição Individual)
    // ======================================================
    if (nomeAba === 'Informações do Produto') {
      if (linha < 2) return;

      // Auto-Limpeza (Delete no Nome)
      if (coluna === 1) {
        const valorNome = String(e.value || aba.getRange(linha, 1).getValue() || "").trim();
        if (!valorNome) {
           const rangeLinha = aba.getRange(linha, 1, 1, 21);
           rangeLinha.clearContent();         
           rangeLinha.clearDataValidations(); 
           rangeLinha.clearNote();            
           return; 
        }
      }

      // Gatilhos Individuais
      const C_TEMPO  = 8;  // H
      const C_MARKUP = 9;  // I
      const C_TAXA   = 10; // J
      const C_FILAM  = 11; // K

      if (coluna === C_TEMPO) {
        e.source.toast("Recalculando Manutenção...", "⚙️ Processando");
        if (typeof handleCalculoManutencao === "function") handleCalculoManutencao(aba, linha);
      }
      else if (coluna === C_MARKUP) {
        e.source.toast("Atualizando Preços...", "💲 Precificação");
        if (typeof handleValorMinimoVenda === "function") handleValorMinimoVenda(aba, linha);
      }
      else if (coluna === C_TAXA || coluna === C_FILAM) {
        e.source.toast("Recalculando Total...", "💰 Custos");
        if (typeof handleCustoFixoETotal === "function") handleCustoFixoETotal(aba, linha);
      }

      if ([C_TEMPO, C_MARKUP, C_TAXA, C_FILAM].includes(coluna)) {
        if (typeof atualizarResumoProdutos === "function") atualizarResumoProdutos();
      }
      return;
    }

    // ======================================================
    // 6. OUTROS CAMINHOS
    // ======================================================
    if (nomeAba === 'Relatório de venda') {
      if (typeof handleRelatorioVendas_onEdit === "function") handleRelatorioVendas_onEdit(aba, linha, coluna);
      return;
    }
    if (nomeAba === 'Cadastro de Filamentos') {
      if (typeof handleCadastroFilamentos_OnEdit === "function") handleCadastroFilamentos_OnEdit(e);
      return;
    }
    if (nomeAba === 'Peças Produzidas') {
      if (linha < 2) return;
      if (typeof handleListaProdutosPecas === "function") handleListaProdutosPecas(aba, linha, coluna);
      if (typeof handlePreencherPecaPorProduto === "function") handlePreencherPecaPorProduto(aba, linha, coluna);
      return;
    }
    if (nomeAba === 'Construtor de Produto') {
      if (linha < 2) return;
      if (typeof handleConstrutor_Principal === "function") handleConstrutor_Principal(aba, linha, coluna);
      return;
    }

  } catch (erroGeral) {
    Logger.log("Erro CRÍTICO no onEdit: " + erroGeral);
  } finally {
    travaOnEdit = false;
  }
}