/**
 * MÓDULO: CadastroFilamentos.gs
 * Versão: Dinâmica (Aprende novos itens ao digitar)
 */

function handleCadastroFilamentos_OnEdit(e) {
  const aba = e.source.getActiveSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  if (aba.getName() !== 'Cadastro de Filamentos' || row < 2) return;

  const COL_PRECO  = 7;  // G
  const COL_QTD    = 8;  // H
  const COL_CUSTO  = 9;  // I
  const COL_STATUS = 10; // J

  // 1. Se mexeu em Tipo(3), Marca(4) ou Cor(5) -> Atualiza as listas suspensas
  if ([3, 4, 5].includes(col)) {
    atualizarListasSuspensas(aba);
    // Remove o "Verificado" pois o item mudou
    aba.getRange(row, COL_STATUS).clearContent();
  }

  // 2. Se mexeu em Preço ou Quantidade -> Recalcula Custo/g
  if (col === COL_PRECO || col === COL_QTD) {
    const precoRaw = aba.getRange(row, COL_PRECO).getValue();
    const qtdRaw   = aba.getRange(row, COL_QTD).getValue();

    const preco = Number(precoRaw);
    const qtd   = Number(qtdRaw);

    if (!isFinite(preco) || !isFinite(qtd) || preco <= 0 || qtd <= 0) {
      aba.getRange(row, COL_CUSTO).setValue(""); 
      return;
    }

    const custo = preco / qtd;
    aba.getRange(row, COL_CUSTO).setValue(Number(custo.toFixed(4)));
    
    // Invalida o status de estoque se alterou cadastro, para forçar nova conferência
    aba.getRange(row, COL_STATUS).clearContent();
  }
}

/**
 * Função que lê a coluna, adiciona o item novo à lista e reaplica a validação.
 * IMPORTANTE: Usa setAllowInvalid(true) para permitir que o usuário digite novos itens.
 */
function atualizarListasSuspensas(abaRecibida) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = abaRecibida || ss.getSheetByName('Cadastro de Filamentos');
  
  const ultimaLinha = aba.getLastRow();
  // Se a planilha estiver vazia (só cabeçalho), considera linha 2 para frente para evitar erros
  const linhasDados = ultimaLinha > 1 ? ultimaLinha : 2; 

  // Pega todos os dados já digitados nas colunas C, D, E
  // (Do range C2 até E_ultimaLinha)
  const dados = aba.getRange(2, 3, linhasDados, 3).getValues(); 

  // Listas Básicas (Sugestões iniciais para não começar vazio)
  const tiposBase = ["PLA","PLA+","PETG","ABS","ASA","TPU","Nylon","Wood","Carbon Fiber","Silk PLA","High Temp","HIPS","PVA","PP","PEEK","PEI","PET","PC","Resina","Bio-based","Flex","Matte PLA", "Hyper-PLA", "Hyper-ABS"];
  const marcasBase = ["Creality","Elegoo","Anycubic","ESun","Sunlu","Polymaker","Prusament","Overture","Sainsmart","3DWarrior","Fillamentum","ColorFabb","Hatchbox","Fiberlogy","3DFila","SmartFil","Genérica", "National 3D", "Voolt3D"];
  const coresBase = ["Preto","Branco","Cinza","Azul","Azul Claro","Azul Escuro","Vermelho","Verde","Verde Claro","Verde Escuro","Amarelo","Laranja","Roxo","Rosa","Bege","Marrom","Transparente","Dourado","Prata","Bronze","Cobre","Turquesa","Pérola","Ciano","Magenta","Caramelo","Grafite"];

  // Sets para garantir valores únicos (Junta o que já existe na planilha + Bases)
  const tipos = new Set(tiposBase);
  const marcas = new Set(marcasBase);
  const cores = new Set(coresBase);

  // Varre o que está escrito na planilha e adiciona aos Sets
  for (let i = 0; i < dados.length; i++) {
    if (dados[i][0]) tipos.add(String(dados[i][0]).trim()); // Coluna C (Tipo)
    if (dados[i][1]) marcas.add(String(dados[i][1]).trim()); // Coluna D (Marca)
    if (dados[i][2]) cores.add(String(dados[i][2]).trim()); // Coluna E (Cor)
  }

  // Define a regra: .setAllowInvalid(true) é o segredo para permitir digitar novos
  const criarRegra = (listaSet) => {
    return SpreadsheetApp.newDataValidation()
      .requireValueInList([...listaSet].sort(), true) // true = mostra dropdown
      .setAllowInvalid(true) // <--- ISSO PERMITE DIGITAR NOVO SEM ERRO BLOQUEANTE
      .build();
  };

  // Aplica nas colunas inteiras (da linha 2 até o fim ou até 500 para garantir espaço)
  // Usamos um range grande para que novas linhas já tenham o dropdown
  const rangeDestino = 500; 
  
  aba.getRange(2, 3, rangeDestino).setDataValidation(criarRegra(tipos));  // Col C
  aba.getRange(2, 4, rangeDestino).setDataValidation(criarRegra(marcas)); // Col D
  aba.getRange(2, 5, rangeDestino).setDataValidation(criarRegra(cores));  // Col E
}

// Função manual para destravar a planilha agora (caso esteja com erro de validação travada)
function FORCAR_DESTRAVAMENTO_LISTAS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName('Cadastro de Filamentos');
  atualizarListasSuspensas(aba);
  SpreadsheetApp.getUi().alert("✅ Listas atualizadas e destravadas! Agora você pode digitar novos itens.");
}