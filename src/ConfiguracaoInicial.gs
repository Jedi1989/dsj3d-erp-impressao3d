/**
 * MÓDULO: ConfiguracaoInicial.gs
 */

function iniciarFluxoConfiguracao() {
  const props = PropertiesService.getScriptProperties();
  const setupFeito = props.getProperty("SETUP_COMPLETED");
  
  // SE JÁ FEZ O SETUP, NÃO DEIXA ABRIR O MODO EDIÇÃO NOVAMENTE
  if (setupFeito === "TRUE") {
    SpreadsheetApp.getUi().alert("🔒 As configurações iniciais já foram carregadas e o Sistema já foi Iniciado");
    abrirSidebar();
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaOrigem = ss.getSheetByName("Configurações Iniciais");
  
  if (abaOrigem) {
    const celulaTempo = abaOrigem.getRange("B39");
    
    // Só cria validação se ainda não estiver travada (fundo branco/padrão)
    // Se estiver cinza (#e0e0e0), o script entende que já foi travado antes
    if (celulaTempo.getBackground() !== "#e0e0e0" && celulaTempo.getValue() === "") {
        const regra = SpreadsheetApp.newDataValidation()
          .requireValueInList(['Horas Decimais', 'Minutos'], true)
          .setAllowInvalid(false)
          .build();
        celulaTempo.setDataValidation(regra);
        celulaTempo.setValue("Horas Decimais");
    }
  }

  props.setProperty("SIDEBAR_MODE", "SETUP");
  irPara_("Configurações Iniciais");
  abrirSidebar();
}

function processarCarregamentoInicial() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaOrigem = ss.getSheetByName("Configurações Iniciais");
  const props = PropertiesService.getScriptProperties();
  
  if (!abaOrigem) return;

  // --- TRAVAMENTO LÓGICO ---
  if (props.getProperty("SETUP_COMPLETED") === "TRUE") {
    throw new Error("O sistema já foi configurado. Contate o suporte se precisar resetar.");
  }

  // 1. CARREGA TAXAS
  const abaTaxas = ss.getSheetByName("Taxas e Formas de Pagamento");
  if (abaTaxas) {
    abaTaxas.getRange("C2:C15").setValues(abaOrigem.getRange("B3:B16").getValues());
    abaTaxas.getRange("C16").setValue(abaOrigem.getRange("B17").getValue()); 
    abaTaxas.getRange("C17").setValue(abaOrigem.getRange("B18").getValue()); 
    abaTaxas.getRange("C18").setValue(abaOrigem.getRange("B19").getValue()); 
    abaTaxas.getRange("C19").setValue(abaOrigem.getRange("B20").getValue()); 
    abaTaxas.getRange("C21").setValue(abaOrigem.getRange("B21").getValue()); 
  }

  // 2. MARKETPLACES
  const abaMkt = ss.getSheetByName("MarketPlace-Taxas");
  if (abaMkt) {
    abaMkt.getRange("B2:B7").setValues(abaOrigem.getRange("H4:H9").getValues());
    abaMkt.getRange("D2:D9").setValues(abaOrigem.getRange("H12:H19").getValues());
  }

  // 3. CUSTO FIXO
  const abaFixo = ss.getSheetByName("Custo Fixo");
  if (abaFixo) {
    abaFixo.getRange("C3:C10").setValues(abaOrigem.getRange("E3:E10").getValues());
    abaFixo.getRange("E3").setValue(abaOrigem.getRange("G24").getValue());
  }

  // 4. MANUTENÇÃO
  const abaManut = ss.getSheetByName("Manutenção/Amortização");
  if (abaManut) {
    if (abaManut.getLastRow() > 2) abaManut.getRange("C3:E50").clearContent();
    const rangeLinhas = 13; 
    const colMarca  = abaOrigem.getRange(24, 2, rangeLinhas, 1).getValues();
    const colModelo = abaOrigem.getRange(24, 4, rangeLinhas, 1).getValues();
    const colValor  = abaOrigem.getRange(24, 6, rangeLinhas, 1).getValues();

    abaManut.getRange(3, 3, rangeLinhas, 1).setValues(colMarca);
    abaManut.getRange(3, 4, rangeLinhas, 1).setValues(colModelo);
    abaManut.getRange(3, 5, rangeLinhas, 1).setValues(colValor);
  }

  // =================================================================
  // 5. GESTÃO DE UNIDADE DE TEMPO (TRAVAMENTO DUPLO)
  // =================================================================
  
  let escolhaTempo = abaOrigem.getRange("B39").getValue();
  if (!escolhaTempo) escolhaTempo = "Horas Decimais"; 

  // --- TRAVAMENTO 1: CONFIGURAÇÕES ADICIONAIS (C2) ---
  const abaAdicional = ss.getSheetByName("Configurações Adicionais");
  if (abaAdicional) {
    const celulaDestino = abaAdicional.getRange("C2");
    celulaDestino.setValue(escolhaTempo);
    
    // Remove Dropdown
    celulaDestino.clearDataValidations(); 
    // Pinta de Cinza (Visual Travado)
    celulaDestino.setBackground("#e0e0e0");
    
    // Protege a célula
    try {
      const p = celulaDestino.protect().setDescription('Travado pelo Sistema');
      p.setWarningOnly(true);
    } catch(e) {}
  }

  // --- TRAVAMENTO 2: CONFIGURAÇÕES INICIAIS (B39) ---
  const celulaOrigem = abaOrigem.getRange("B39");
  celulaOrigem.clearDataValidations(); // Remove Dropdown
  celulaOrigem.setBackground("#e0e0e0"); // Pinta de Cinza
  try {
     celulaOrigem.protect().setDescription('Configuração Finalizada');
  } catch(e) {}


  // DEFINE TEXTOS E NOTAS VISUAIS NAS ABAS DE PRODUTO
  let textoCabecalho = "";
  let textoNota = "";

  if (escolhaTempo === "Minutos") {
    textoCabecalho = "Tempo de Impressão (em Minutos)";
    textoNota = "Digite o tempo total em minutos.\n\n" +
                "Exemplos:\n" +
                "• 1 hora = 60\n" +
                "• 1h e 30min = 90\n" +
                "• 2 horas = 120";
  } else {
    textoCabecalho = "Tempo de Impressão (Horas Decimais)";
    textoNota = "Digite o tempo em formato decimal.\n\n" +
                "Exemplos:\n" +
                "• 0,25 = 15 min\n" +
                "• 0,50 = 30 min\n" +
                "• 1,50 = 1h 30min";
  }
  
  const abaConstrutor = ss.getSheetByName("Construtor de Produto");
  if (abaConstrutor) {
    const celula = abaConstrutor.getRange("I1");
    celula.setValue(textoCabecalho);
    celula.setNote(textoNota);
  }

  const abaInfo = ss.getSheetByName("Informações do Produto");
  if (abaInfo) {
    const celula = abaInfo.getRange("H1");
    celula.setValue(textoCabecalho);
    celula.setNote(textoNota);
  }

  // FINALIZAÇÃO
  props.deleteProperty("SIDEBAR_MODE");
  props.setProperty("SETUP_COMPLETED", "TRUE");
  
  SpreadsheetApp.flush();
  recalcularTodosValoresMinimos();
  
  irPara_("Menu Principal"); 
  abrirSidebar();
  
  SpreadsheetApp.getUi().alert("✅ Configurações Carregadas, caso precise altera-las, entre no Menu de Configurações!");
}

function getSidebarState() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("SETUP_COMPLETED") === "TRUE") {
    return "NORMAL"; 
  }
  return props.getProperty("SIDEBAR_MODE") || "NORMAL";
}