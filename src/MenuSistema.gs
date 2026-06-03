/**
 * MÓDULO: MenuSuperior.gs
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  ui.createMenu('⚙️ Sistema DSJ.3D')
    .addItem('📱 Abrir Menu Lateral (Navegação)', 'abrirSidebar') 
    .addSeparator()
    .addItem('🛠️ MODO MANUTENÇÃO (Mostrar todas as abas)', 'mostrarTudoParaManutencao')
    .addSeparator()
    .addItem('📦 Atualizar Estoque de Filamentos', 'atualizarEstoqueFilamento')
    .addItem('🚀 Processar Baixa de Produção', 'processarBaixaEstoqueProducao') 
    .addSeparator()
    .addItem('🔄 Forçar Atualização do Resumo', 'atualizarResumoViaMenu')
    .addToUi();
}

/**
 * FERRAMENTA DE ADMINISTRAÇÃO
 * Use esta função para "Zerar" o sistema antes de gerar o link de cópia
 */
function resetarSistemaCompleto() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const propsScript = PropertiesService.getScriptProperties();

  // 1. LIMPA AS PROPRIEDADES INTERNAS (MEMÓRIA DO SISTEMA)
  propsScript.deleteProperty("SETUP_COMPLETED");
  propsScript.deleteProperty("SIDEBAR_MODE");
    
  // 2. DESTRAVA A ABA "CONFIGURAÇÕES INICIAIS" (B39)
  const abaOrigem = ss.getSheetByName("Configurações Iniciais");
  if (abaOrigem) {
    const celula = abaOrigem.getRange("B39");

    // Pede as proteções para a ABA (Sheet), não para a Célula
    const protecoes = abaOrigem.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    
    protecoes.forEach(p => {
      // Remove apenas a proteção criada (pelo nome)
      if (p.getDescription() === 'Configuração Finalizada') {
        p.remove();
      }
    });

    // Restaura o visual original (Fundo Branco + Dropdown)
    celula.setBackground(null); 
    const regra = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Horas Decimais', 'Minutos'], true)
      .setAllowInvalid(false)
      .build();
    celula.setDataValidation(regra);
    celula.setValue("Horas Decimais"); // Valor padrão
  }

  // 3. DESTRAVA A ABA "CONFIGURAÇÕES ADICIONAIS" (C2)
  const abaAdicional = ss.getSheetByName("Configurações Adicionais");
  if (abaAdicional) {
    const celula = abaAdicional.getRange("C2");

    // Pede as proteções para a ABA (Sheet)
    const protecoes = abaAdicional.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    
    protecoes.forEach(p => {
      if (p.getDescription() === 'Travado pelo Sistema') {
        p.remove();
      }
    });

    // Restaura o visual
    celula.setBackground(null);
    celula.clearDataValidations(); 
    celula.clearContent(); // Limpa o valor gravado
  }

  ui.alert("♻️ SISTEMA RESETADO COM SUCESSO!\n\nO sistema está limpo. Você já pode gerar o link de cópia (/copy) para a comunidade!");
}