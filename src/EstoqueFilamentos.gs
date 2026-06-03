/**
 * MÓDULO: EstoqueFilamentos.gs
 */

// =========================================================
// BOTÕES DO MENU
// =========================================================

function atualizarEstoqueFilamento() {
  recalcularEstoqueGeral();
  SpreadsheetApp.getUi().alert('✅ Estoque Recalculado!\nAs perdas foram distribuídas proporcionalmente à receita de cada produto.');
}

function processarBaixaEstoqueProducao() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Tenta validar a produção
  const resultadoValidacao = verificarViabilidadeProducao(ss);
  
  if (resultadoValidacao.aprovado) {
    // SE APROVADO: Marca os checks e atualiza
    marcarItensComoProcessados();
    recalcularEstoqueGeral();
    ui.alert('✅ Baixa realizada com sucesso!\nO estoque foi atualizado considerando produção + perdas.');
  } else {
    // SE REPROVADO: Mostra o erro
    ui.alert('🚫 BLOQUEIO DE SEGURANÇA \n\n' + resultadoValidacao.mensagem);
  }
}

// =========================================================
// LÓGICA DE VERIFICAÇÃO (TRAVA DE SEGURANÇA)
// =========================================================
function verificarViabilidadeProducao(ss) {
  const abaCadastro = ss.getSheetByName('Cadastro de Filamentos');
  const abaPecas    = ss.getSheetByName('Peças Produzidas');
  const abaEstoque  = ss.getSheetByName('Estoque de Filamentos');

  if (!abaCadastro || !abaPecas || !abaEstoque) {
    return { aprovado: false, mensagem: 'Abas não encontradas.' };
  }

  const limiteSeguranca = Number(abaEstoque.getRange('C1').getValue()) || 0;

  // 1. MONTA O ESTOQUE VIRTUAL (Entradas)
  const estoqueVirtual = new Map(); 
  const dadosCad = abaCadastro.getDataRange().getValues();
  for (let i = 1; i < dadosCad.length; i++) {
    const chave = `${dadosCad[i][2]} | ${dadosCad[i][3]} | ${dadosCad[i][4]}`.trim();
    const qtd = Number(dadosCad[i][7]) || 0;
    if (dadosCad[i][2]) {
      estoqueVirtual.set(chave, (estoqueVirtual.get(chave) || 0) + qtd);
    }
  }

  // --- SUBTRAI O QUE JÁ FOI BAIXADO (Check ✅) ---
  const dadosPecas = abaPecas.getDataRange().getValues();
  for (let i = 1; i < dadosPecas.length; i++) {
    const statusCheck = String(dadosPecas[i][8]); // Col I
    if (statusCheck !== '✅') continue; 

    const qtdPecas = Number(dadosPecas[i][0]);
    const textoInfo = String(dadosPecas[i][4]);
    const perdaExtra = Number(dadosPecas[i][9]) || 0; // Coluna J (Perdas)

    if (qtdPecas && textoInfo) {
       processarConsumoVirtual(estoqueVirtual, textoInfo, qtdPecas, abaPecas, i, perdaExtra);
    }
  }

  // 2. SIMULA A NOVA PRODUÇÃO (Sem Check)
  let mensagemErro = "";
  let temErro = false;

  for (let i = 1; i < dadosPecas.length; i++) {
    const statusCheck = String(dadosPecas[i][8]); 
    if (statusCheck === '✅') continue; 

    const qtdSolicitada = Number(dadosPecas[i][0]);
    const nomePeca = String(dadosPecas[i][1]) || ("Linha " + (i+1));
    const textoInfo = String(dadosPecas[i][4]);
    const perdaSimulada = Number(dadosPecas[i][9]) || 0; // Coluna J
    
    if (!qtdSolicitada || !textoInfo) continue;

    const componentes = extrairComponentes(textoInfo, qtdSolicitada, abaPecas, i);
    
    // Rateia a perda
    distribuirPerdaNosComponentes(componentes, perdaSimulada);

    // ANÁLISE DE GARGALO
    let falhaNestaPeca = false;
    let filamentoLimitante = "";
    let saldoDoLimitante = 0;
    let maximoPossivelSugestao = Infinity; // Para descobrir quantas dá pra fazer

    componentes.forEach(comp => {
      const saldoAtual = estoqueVirtual.get(comp.chave) || 0;
      const disponivelParaUso = saldoAtual - limiteSeguranca; 
      
      // Cálculo Reverso: Quantas peças consigo fazer com o saldo atual?
      // Peso da Peça Real = (Peso Total Rateado / Qtd Solicitada)
      const pesoPorPecaReal = comp.pesoTotal / qtdSolicitada;
      const possivel = Math.floor(disponivelParaUso / pesoPorPecaReal);

      // O gargalo é o menor número possível entre todos os componentes (cores)
      if (possivel < maximoPossivelSugestao) {
         maximoPossivelSugestao = possivel;
      }

      // Se faltar material
      if (comp.pesoTotal > disponivelParaUso) {
         falhaNestaPeca = true;
         filamentoLimitante = comp.chave;
         saldoDoLimitante = saldoAtual;
      }
    });

    if (falhaNestaPeca) {
      temErro = true;
      if (maximoPossivelSugestao < 0) maximoPossivelSugestao = 0;

      mensagemErro += `⚠️ PRODUTO: "${nomePeca}"\n`;
      mensagemErro += `   🚫 Estoque Insuficiente\n`;
      mensagemErro += `   🧵 Faltará: ${filamentoLimitante}\n`;
      mensagemErro += `   📉 Estoque Atual: ${saldoDoLimitante.toFixed(1)}g\n`;
      mensagemErro += `   💡 Você consegue produzir apenas: ${maximoPossivelSugestao} un\n`; // <--- AQUI ESTÁ ELA DE VOLTA
      mensagemErro += `   ------------------------------------------------\n`;
    } else {
      // Debita do virtual para a próxima linha
      componentes.forEach(comp => {
        const saldo = estoqueVirtual.get(comp.chave) || 0;
        estoqueVirtual.set(comp.chave, saldo - comp.pesoTotal);
      });
    }
  }

  return { aprovado: !temErro, mensagem: mensagemErro };
}

// === FUNÇÕES AUXILIARES ===

// Função dedicada a ratear a perda
function distribuirPerdaNosComponentes(componentes, perdaTotal) {
  if (perdaTotal <= 0 || componentes.length === 0) return;

  // 1. Calcula o peso unitário total da receita (para saber a % de cada cor)
  const pesoReceitaTotal = componentes.reduce((acc, c) => acc + c.pesoUnitario, 0);

  // 2. Distribui a perda
  componentes.forEach(c => {
     if (pesoReceitaTotal > 0) {
        // Ratio = Peso desta cor / Peso total da peça
        const ratio = c.pesoUnitario / pesoReceitaTotal;
        // Adiciona a parcela da perda ao peso total que será debitado
        c.pesoTotal += (perdaTotal * ratio);
     } else {
        // Fallback
        if (c === componentes[0]) c.pesoTotal += perdaTotal;
     }
  });
}

function extrairComponentes(textoInfo, qtdPecas, abaPecas, indexLinha) {
  const lista = []; // { chave, pesoUnitario, pesoTotal }

  if (textoInfo.includes("|")) {
    const partes = textoInfo.split("|");
    if (partes.length >= 3) {
      const chave = `${partes[0].trim()} | ${partes[1].trim()} | ${partes[2].trim()}`;
      const pesoTotalLinha = Number(abaPecas.getRange(indexLinha + 1, 4).getValue()) || 0; 
      const pesoUnit = pesoTotalLinha / qtdPecas;
      lista.push({ chave: chave, pesoUnitario: pesoUnit, pesoTotal: pesoTotalLinha });
    }
  } else if (textoInfo.includes("MULTICORES")) {
    const nota = abaPecas.getRange(indexLinha + 1, 5).getNote();
    if (nota) {
      const linhasNota = nota.split("\n");
      linhasNota.forEach(linha => {
        const regex = /:\s*(.+?)\s+-\s+(.+?)\s+\((.+?)\)\s+\|\s+(\d+(?:\.\d+)?)g/;
        const match = linha.match(regex);
        if (match) {
          const chave = `${match[1].trim()} | ${match[2].trim()} | ${match[3].trim()}`;
          const pesoUnit = Number(match[4]);
          lista.push({ chave: chave, pesoUnitario: pesoUnit, pesoTotal: pesoUnit * qtdPecas });
        }
      });
    }
  }
  return lista;
}

function processarConsumoVirtual(mapa, textoInfo, qtdPecas, abaPecas, indexLinha, perdaExtra) {
  const comps = extrairComponentes(textoInfo, qtdPecas, abaPecas, indexLinha);
  
  // Rateio inteligente
  distribuirPerdaNosComponentes(comps, perdaExtra);

  comps.forEach(c => {
    const saldo = mapa.get(c.chave) || 0;
    mapa.set(c.chave, saldo - c.pesoTotal);
  });
}

// =========================================================
// NÚCLEO CENTRAL DO ESTOQUE (Recálculo Definitivo)
// =========================================================
function recalcularEstoqueGeral() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaCadastro = ss.getSheetByName('Cadastro de Filamentos');
  const abaPecas    = ss.getSheetByName('Peças Produzidas');
  const abaEstoque  = ss.getSheetByName('Estoque de Filamentos');

  if (!abaCadastro || !abaPecas || !abaEstoque) return;

  const estoqueMap = new Map();

  // 1. SOMA AS ENTRADAS
  const dadosCadastro = abaCadastro.getDataRange().getValues();
  for (let i = 1; i < dadosCadastro.length; i++) {
    const tipo  = String(dadosCadastro[i][2] || '').trim();
    const marca = String(dadosCadastro[i][3] || '').trim();
    const cor   = String(dadosCadastro[i][4] || '').trim();
    const qtd   = Number(dadosCadastro[i][7]);

    if (tipo && marca && cor && !isNaN(qtd)) {
      const chave = `${tipo} | ${marca} | ${cor}`;
      const saldoAtual = estoqueMap.get(chave) || 0;
      estoqueMap.set(chave, saldoAtual + qtd);
      
      if(abaCadastro.getMaxColumns() >= 10) {
         abaCadastro.getRange(i + 1, 10).setValue('✅');
      }
    }
  }

  // 2. SUBTRAI SAÍDAS
  const dadosPecas = abaPecas.getDataRange().getValues();
  for (let i = 1; i < dadosPecas.length; i++) {
    const qtdPecas = Number(dadosPecas[i][0]);
    const textoInfo = String(dadosPecas[i][4]);
    const perdaExtra = Number(dadosPecas[i][9]) || 0; // Coluna J
    
    if (!qtdPecas || !textoInfo) continue;

    const comps = extrairComponentes(textoInfo, qtdPecas, abaPecas, i);
    
    // Rateio
    distribuirPerdaNosComponentes(comps, perdaExtra);

    comps.forEach(c => {
       if (estoqueMap.has(c.chave)) {
          const saldo = estoqueMap.get(c.chave);
          estoqueMap.set(c.chave, saldo - c.pesoTotal);
       }
    });
  }

  // 3. GRAVA RESULTADO
  const ultimaLinhaEstoque = abaEstoque.getLastRow();
  if (ultimaLinhaEstoque > 2) {
    abaEstoque.getRange(3, 1, ultimaLinhaEstoque - 2, 4).clearContent();
  }

  const novaLista = [];
  estoqueMap.forEach((qtd, chave) => {
    const [tipo, marca, cor] = chave.split(' | ');
    const saldoFinal = qtd < 0 ? 0 : qtd; 
    novaLista.push([tipo, marca, cor, saldoFinal]);
  });

  if (novaLista.length > 0) {
    novaLista.sort((a, b) => a[0].localeCompare(b[0]));
    abaEstoque.getRange(3, 1, novaLista.length, 4).setValues(novaLista);
  }
}

function marcarItensComoProcessados() {
  const aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Peças Produzidas');
  if (!aba) return;
  const lastRow = aba.getLastRow();
  if (lastRow < 2) return;
  
  const dados = aba.getRange(2, 1, lastRow-1, 1).getValues();
  for(let i=0; i<dados.length; i++){
    if(dados[i][0]) { 
       aba.getRange(i+2, 9).setValue('✅');
    }
  }
}