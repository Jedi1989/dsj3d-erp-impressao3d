/**
 * MÓDULO: FuncoesInterAbas.gs
 */

var travaOnEdit = false;

// =================================================================================
// FUNÇÃO 1: CONSTRUÇÃO E SINCRONIZAÇÃO INTELIGENTE
// =================================================================================
function finalizarConstrucaoProduto() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaCons = ss.getSheetByName('Construtor de Produto');
  const abaInfo = ss.getSheetByName('Informações do Produto');
  
  if (!abaCons || !abaInfo) {
    SpreadsheetApp.getUi().alert("❌ Erro: Abas necessárias não encontradas.");
    return;
  }

  // 1. MAPEAR O BANCO DE DADOS ATUAL (Para saber o que já existe e comparar valores)
  // Estrutura do Map: { "ID001": { linha: 5, peso: 10.5, tempo: 60, texto: "PLA..." } }
  const dbMap = mapearBancoDeDados(abaInfo);

  // 2. LER O CONSTRUTOR
  const lastRowCons = abaCons.getLastRow();
  if (lastRowCons < 2) {
     SpreadsheetApp.getUi().alert("⚠️ O Construtor está vazio.");
     return;
  }
  const todosDados = abaCons.getRange(1, 1, lastRowCons, 13).getValues(); 

  // 3. AGRUPAR LINHAS DO CONSTRUTOR POR ID
  const produtosNoConstrutor = {}; 
  
  for (let i = 1; i < todosDados.length; i++) {
     const id = String(todosDados[i][1]).trim(); // Col B (ID)
     const nome = String(todosDados[i][0]).trim(); // Col A (Nome)
     
     if (id) {
       if (!produtosNoConstrutor[id]) {
         produtosNoConstrutor[id] = { nome: nome, linhas: [] };
       }
       if(nome) produtosNoConstrutor[id].nome = nome; // Atualiza nome se tiver
       produtosNoConstrutor[id].linhas.push(todosDados[i]);
     }
  }

  // 4. PROCESSAR: NOVO vs ATUALIZAÇÃO
  let listaNovos = [];
  let listaAlterados = []; // Guarda strings: "Nome (Peso: 10->5)"
  
  const idsParaProcessar = Object.keys(produtosNoConstrutor);

  idsParaProcessar.forEach(id => {
     const dadosBrutos = produtosNoConstrutor[id];
     // Calcula os totais (Peso Consolidado, Tempo Total, etc) baseados no Construtor agora
     const produtoCalculado = calcularTotaisDoProduto(id, dadosBrutos.nome, dadosBrutos.linhas);

     // VERIFICAÇÃO: O produto já existe?
     if (dbMap.has(id)) {
        // --- JÁ EXISTE: VERIFICAR MUDANÇAS ---
        const dadosAntigos = dbMap.get(id);
        const relatorioMudanca = verificarMudancas(dadosAntigos, produtoCalculado);
        
        // Se houve mudança real nos valores críticos
        if (relatorioMudanca.mudou) {
           // Sobrescreve na linha exata onde ele já estava
           escreverProdutoNaLinha(abaInfo, dadosAntigos.linha, produtoCalculado);
           listaAlterados.push(`• ${produtoCalculado.nome}\n   ${relatorioMudanca.texto}`);
        }
     } else {
        // --- NÃO EXISTE: CRIAR NOVO ---
        const novaLinha = abaInfo.getLastRow() + 1;
        escreverProdutoNaLinha(abaInfo, novaLinha, produtoCalculado);
        listaNovos.push(`• ${produtoCalculado.nome}`);
     }
  });

  // 5. ATUALIZAÇÃO AUTOMÁTICA DO RESUMO
  if (typeof atualizarResumoProdutos === "function") {
      atualizarResumoProdutos(false);
  }

  // 6. POP-UP DE RELATÓRIO
  let mensagemFinal = "";
  
  if (listaAlterados.length > 0) {
    mensagemFinal += "🛠️ PRODUTOS ATUALIZADOS:\n" + listaAlterados.join("\n") + "\n\n";
    mensagemFinal += "----------------------------------\n\n";
  }
  
  if (listaNovos.length > 0) {
    mensagemFinal += "✨ NOVOS PRODUTOS CADASTRADOS:\n" + listaNovos.join("\n") + "\n\n";
  }

  if (mensagemFinal !== "") {
    SpreadsheetApp.getUi().alert("✅ PROCESSO CONCLUÍDO!\n\n" + mensagemFinal);
  } else {
    SpreadsheetApp.getUi().alert("⚠️ Nenhuma alteração detectada.\nTodos os produtos do construtor já estão cadastrados e idênticos.");
  }
}

// =================================================================================
// HELPERS DE LÓGICA
// =================================================================================

// Lê a aba de informações e cria um mapa para comparação rápida
function mapearBancoDeDados(abaInfo) {
  const map = new Map();
  const lastRow = abaInfo.getLastRow();
  if (lastRow < 2) return map;

  // Lemos as colunas chave: ID(B), Peso(C), Info(D), Tempo(H)
  const dados = abaInfo.getRange(2, 1, lastRow - 1, 9).getValues(); 
  
  for (let i = 0; i < dados.length; i++) {
    const id = String(dados[i][1]).trim();
    if (id) {
      map.set(id, {
        linha: i + 2, // Linha real na planilha
        peso: Number(dados[i][2]) || 0,
        texto: String(dados[i][3]).trim(),
        tempo: Number(dados[i][7]) || 0, // Col H é índice 7
        nome: String(dados[i][0]).trim()
      });
    }
  }
  return map;
}

// Transforma as linhas do construtor em um Objeto Produto consolidado
function calcularTotaisDoProduto(idPai, nomeProduto, linhasDados) {
  let pesoConsolidado = 0;
  let custoFilamentoTotal = 0;
  let tempoTotal = 0;
  let margem = 0;
  let taxaExtra = "Não";
  let bico = "";
  let textoNota = "📋 DETALHAMENTO TÉCNICO:\n";
  let listaResumo = [];

  linhasDados.forEach(linha => {
      const identif = String(linha[2]).trim(); // Col C
      const peso    = Number(linha[3]) || 0;   // Col D
      const tipo    = String(linha[4] || "").trim(); // Col E
      const marca   = String(linha[5] || "").trim(); // Col F
      const cor     = String(linha[6] || "").trim(); // Col G
      const bicoLinha = String(linha[7] || "");      // Col H
      const custoLinha = Number(linha[11]) || 0;     // Col L
      const custoG     = Number(linha[12]) || 0;     // Col M

      pesoConsolidado += peso;
      custoFilamentoTotal += custoLinha;

      // Pega dados da linha principal
      if (identif === "Cor 1" || identif === "Não" || identif === "Cor Única") {
        tempoTotal = linha[8]; // Col I
        margem     = linha[9]; // Col J
        taxaExtra  = linha[10]; // Col K
        bico       = bicoLinha;
      }

      if (tipo && marca) {
        listaResumo.push(`${tipo} | ${marca} | ${cor}`);
        textoNota += `• ${identif}: ${tipo} - ${marca} (${cor}) | ${peso}g | R$${custoG.toFixed(2)}/g\n`;
      }
  });

  if (!nomeProduto) nomeProduto = "Produto Sem Nome (" + idPai + ")";
  let textoCelula = listaResumo.length === 1 ? listaResumo[0] : "MULTICORES (Passe o mouse ⚠️)";

  return {
    id: idPai,
    nome: nomeProduto,
    peso: Number(pesoConsolidado.toFixed(2)),
    textoCelula: textoCelula,
    textoNota: textoNota,
    bico: bico,
    tempo: Number(tempoTotal.toFixed(2)),
    margem: margem,
    taxaExtra: taxaExtra,
    custoFilamentoTotal: custoFilamentoTotal
  };
}

// Compara Antigo vs Novo e gera o relatório de diferenças
function verificarMudancas(antigo, novo) {
  let mudou = false;
  let detalhes = [];

  // Tolerância pequena para erros de ponto flutuante
  const dif = (a, b) => Math.abs(a - b) > 0.01;

  if (dif(antigo.peso, novo.peso)) {
    mudou = true;
    detalhes.push(`Peso: ${antigo.peso}g ➔ ${novo.peso}g`);
  }

  if (dif(antigo.tempo, novo.tempo)) {
    mudou = true;
    detalhes.push(`Tempo: ${antigo.tempo} ➔ ${novo.tempo}`);
  }

  // Verifica se a composição de materiais mudou (ex: Trocou cor)
  // Ignora espaços para comparação
  if (antigo.texto.replace(/\s/g, "") !== novo.textoCelula.replace(/\s/g, "")) {
    mudou = true;
    detalhes.push(`Material/Cor alterado`);
  }

  // Se mudou o nome mas manteve o ID
  if (antigo.nome !== novo.nome) {
    mudou = true;
    detalhes.push(`Nome atualizado`);
  }

  return { mudou: mudou, texto: detalhes.join(", ") };
}

// Escreve os dados na planilha (serve para Criar ou Atualizar)
function escreverProdutoNaLinha(abaInfo, linhaDestino, p) {
  abaInfo.getRange(linhaDestino, 1).setValue(p.nome); 
  abaInfo.getRange(linhaDestino, 2).setValue(p.id);       
  abaInfo.getRange(linhaDestino, 3).setValue(p.peso); 
  
  const celulaDetalhe = abaInfo.getRange(linhaDestino, 4); 
  celulaDetalhe.setValue(p.textoCelula);
  celulaDetalhe.setNote(p.textoNota); 
  
  abaInfo.getRange(linhaDestino, 7).setValue(p.bico);
  abaInfo.getRange(linhaDestino, 8).setValue(p.tempo); 
  abaInfo.getRange(linhaDestino, 9).setValue(p.margem);     
  
  const celExtra = abaInfo.getRange(linhaDestino, 10); 
  const regraExtra = SpreadsheetApp.newDataValidation().requireValueInList(['Sim', 'Não'], true).build();
  celExtra.setDataValidation(regraExtra).setValue(p.taxaExtra);

  abaInfo.getRange(linhaDestino, 11).setValue(p.custoFilamentoTotal);

  // Dispara recálculo de custos
  if (typeof handleCalculoManutencao === "function") {
     handleCalculoManutencao(abaInfo, linhaDestino); 
  }
  SpreadsheetApp.flush();
}

// =================================================================================
// FUNÇÃO 2: ATUALIZAR RESUMO DE VENDAS
// =================================================================================
function atualizarResumoProdutos(mostrarAlerta = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaInfo = ss.getSheetByName('Informações do Produto');
  const abaResumo = ss.getSheetByName('Produtos(resumo para vendas)');

  if (!abaInfo || !abaResumo) return;

  const lastRow = abaInfo.getLastRow();
  if (lastRow < 2) {
    abaResumo.getRange("A2:I").clearContent();
    return;
  }

  // Colunas: A=Nome, B=ID, I=Margem(8), N=CustoTotal(13), O=Cartao(14), P=Pix(15), Q=Shopee(16), R=ML(17), S=MLP(18)
  const dadosInfo = abaInfo.getRange(2, 1, lastRow - 1, 19).getValues();
  
  const dadosResumo = dadosInfo.map(linha => {
     return [
       linha[0],  // A - Nome
       linha[1],  // B - ID
       linha[13], // N - Custo Total Puro (Idx 13)
       linha[14], // O - Venda Cartão (Idx 14)
       linha[15], // P - Venda Pix (Idx 15)
       linha[16], // Q - Shopee (Idx 16)
       linha[17], // R - ML Clássico (Idx 17)
       linha[18], // S - ML Premium (Idx 18)
       linha[8]   // I - Margem Alvo (Idx 8)
     ];
  });

  const linhasAtuaisResumo = abaResumo.getLastRow();
  if(linhasAtuaisResumo > 1) abaResumo.getRange(2, 1, linhasAtuaisResumo, 9).clearContent();
  
  if (dadosResumo.length > 0) {
    abaResumo.getRange(2, 1, dadosResumo.length, 9).setValues(dadosResumo);
  }
}

// =================================================================================
// FUNÇÃO 3: RECALCULAR TUDO
// =================================================================================
function recalcularTodosValoresMinimos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaProdutos = ss.getSheetByName('Informações do Produto');
  
  if (!abaProdutos) return;
  const ultimaLinha = abaProdutos.getLastRow();
  if (ultimaLinha < 2) return;
  
  ss.toast("Atualizando custos de TODOS os produtos...", "🔄 Recalculando Global");
  const dados = abaProdutos.getRange(2, 1, ultimaLinha - 1, 1).getValues();

  for (let i = 0; i < dados.length; i++) {
    const linha = i + 2;
    const nome = String(dados[i][0]).trim();
    if (!nome) continue; 

    if (typeof handleCalculoManutencao === "function") {
      handleCalculoManutencao(abaProdutos, linha);
    }
  }

  atualizarResumoProdutos();
  ss.toast("Todos os preços e resumo de vendas foram atualizados!", "✅ Concluído");
}