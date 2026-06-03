/**
 * MÓDULO: Navegacao.gs
 */

// ======================================================================
// 1. ABERTURA DA SIDEBAR (Livre)
// ======================================================================
function abrirSidebar() {
  const ui = SpreadsheetApp.getUi();
  
  // Feedback visual discreto
  SpreadsheetApp.getActiveSpreadsheet().toast("Carregando menu...", "DSJ.3D", 1);

  // --- CARREGA A INTERFACE ---
  try {
    const html = HtmlService.createTemplateFromFile('Sidebar')
        .evaluate()
        .setTitle('Navegação DSJ.3D');
    ui.showSidebar(html);
  } catch (e) {
    ui.alert("Erro ao carregar interface: " + e.message);
  }
}

// ======================================================================
// 2. MOTOR DE NAVEGAÇÃO (SUPER FOCO)
// ======================================================================
function irPara_(nomeAba) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaDestino = ss.getSheetByName(nomeAba);
  const todasAbas = ss.getSheets();
  
  if (!abaDestino) {
    SpreadsheetApp.getUi().alert(`⚠️ A aba "${nomeAba}" não foi encontrada. Verifique se o nome dela mudou.`);
    return;
  }

  // 1. Mostra a aba destino e ativa
  abaDestino.showSheet(); 
  abaDestino.activate();

  // 2. Esconde TODAS as outras abas (Superfoco)
  todasAbas.forEach(aba => {
    if (aba.getName() !== nomeAba) {
      try {
        aba.hideSheet();
      } catch (e) {
        // Ignora erro se tentar esconder a última aba visível antes de ativar a nova
      }
    }
  });
}

// ======================================================================
// 3. MAPEAMENTO DOS BOTÕES DA SIDEBAR
// ======================================================================

// Grupo: Menu Principal
function navIrParaMenu() { irPara_("Menu Principal"); }

// Grupo: Vendas & Produtos
function navConstrutor() { irPara_("Construtor de Produto"); }
function navInfoProduto() { irPara_("Informações do Produto"); }
function navVendas() { irPara_("Relatório de venda"); }

// Grupo: Produção & Estoque
function navIrParaProducao() { irPara_("Peças Produzidas"); }
function navIrParaCadFilamento() { irPara_("Cadastro de Filamentos"); }
function navEstoque() { irPara_("Estoque de Filamentos"); }

// Grupo: Gestão (Dashboard)
function navIrParaDashboard() { irPara_("Relatório Consolidado"); }

// Grupo: Configurações
function navConfigTaxas() { irPara_("Taxas e Formas de Pagamento"); }
function navConfigMarketplace() { irPara_("MarketPlace-Taxas"); }
function navConfigCustoFixo() { irPara_("Custo Fixo"); }
function navConfigManutencao() { irPara_("Manutenção/Amortização"); }
function navComeceAqui() { irPara_("Comece Aqui"); }
function navConfigAdicionais() { irPara_("Configurações Adicionais"); }

// ======================================================================
// 4. REDIRECIONAMENTOS E ADMINISTRAÇÃO
// ======================================================================

function navIrParaVendas() { navVendas(); }
function navIrParaEstoqueFilamento() { navEstoque(); }
function navIrParaCadastro() { navInfoProduto(); }
function navIrParaResumo() { irPara_("Produtos(resumo para vendas)"); }

// Função para o MODO MANUTENÇÃO (Resetar visualização)
function mostrarTudoParaManutencao() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abas = ss.getSheets();
  abas.forEach(aba => aba.showSheet());
  SpreadsheetApp.getUi().alert("👁️ Modo Manutenção Ativado: Todas as abas estão visíveis.");
}