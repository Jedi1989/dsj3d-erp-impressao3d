/**
 * MÓDULO: AbaPecasProduzidas.gs
 */

function handleListaProdutosPecas(aba, linha, coluna) {
  const COL_QTD  = 1; // A
  const COL_PROD = 2; // B

  if (coluna !== COL_QTD) return;
  
  const qtd = Number(aba.getRange(linha, COL_QTD).getValue());
  
  // Se a quantidade for apagada ou zero
  if (!qtd || qtd <= 0) {
    // Limpa Produto, ID, Peso, Filamento... e Status
    aba.getRange(linha, COL_PROD, 1, 9).clearContent(); 
    aba.getRange(linha, COL_PROD).clearDataValidations();
    // Limpa nota
    aba.getRange(linha, 5).clearNote(); 
    return;
  }

  const ss = aba.getParent();
  const abaProdutos = ss.getSheetByName('Informações do Produto');
  if (!abaProdutos) return;

  const dadosProdutos = abaProdutos.getDataRange().getValues();
  const nomes = [];

  for (let i = 1; i < dadosProdutos.length; i++) {
    const nome = String(dadosProdutos[i][0]).trim();
    if (nome) nomes.push(nome);
  }

  nomes.sort(); 

  if (nomes.length > 0) {
    const regra = SpreadsheetApp.newDataValidation()
      .requireValueInList(nomes, true)
      .setAllowInvalid(false)
      .build();
    aba.getRange(linha, COL_PROD).setDataValidation(regra);
  }
}

function handlePreencherPecaPorProduto(aba, linha, coluna) {
  const COL_QTD        = 1; // A
  const COL_PROD       = 2; // B
  const COL_ID         = 3; // C
  const COL_PESO_TOTAL = 4; // D
  const COL_FILAMENTO  = 5; // E
  const COL_BICO       = 8; // H
  const COL_STATUS     = 9; // I (Coluna do Check ✅)

  // Só roda se mexer na Qtd ou Nome do Produto
  if (coluna !== COL_QTD && coluna !== COL_PROD) return;

  // --- TRAVA DE SEGURANÇA VISUAL ---
  // Se mexeu na quantidade ou produto, remove o "Check" de status.
  // Isso obriga o usuário a clicar em "Dar Baixa" novamente para conferir o estoque.
  aba.getRange(linha, COL_STATUS).clearContent();

  const qtd = Number(aba.getRange(linha, COL_QTD).getValue());
  const nomeSel = String(aba.getRange(linha, COL_PROD).getValue()).trim();

  // Limpa linha se não tiver produto selecionado
  if (!nomeSel) {
    if (coluna === COL_PROD) {
      aba.getRange(linha, COL_ID, 1, 6).clearContent();
      aba.getRange(linha, COL_FILAMENTO).clearNote(); 
    }
    return;
  }

  const ss = aba.getParent();
  const abaProdutos = ss.getSheetByName('Informações do Produto');
  const prodInfo = buscarProdutoInfoCompleto(abaProdutos, nomeSel);
  if (!prodInfo) return;

  // Extrai dados do banco de dados (Informações do Produto)
  const id        = prodInfo.dados[1];
  const pesoPeca  = Number(prodInfo.dados[2]);
  const textoInfo = String(prodInfo.dados[3]); 
  const bico      = prodInfo.dados[6];
  const linhaOrigem = prodInfo.linhaReal; 

  // --- LÓGICA DE NOTA TÉCNICA (MULTIPLICADOR) ---
  let notaTecnica = abaProdutos.getRange(linhaOrigem, 4).getNote();
  
  if (qtd > 1 && notaTecnica) {
    // Ajusta o título da nota
    notaTecnica = notaTecnica.replace("DETALHAMENTO TÉCNICO:", `📋 DETALHAMENTO (Lote de ${qtd} un):`);
    
    // Multiplica os pesos dentro da nota (Regex procura padrões "| 10g")
    notaTecnica = notaTecnica.replace(/\|\s*([\d\.,]+)g/g, (match, pesoStr) => {
      const pesoUnit = parseFloat(pesoStr.replace(',', '.'));
      if (!isNaN(pesoUnit)) {
         const pesoTotal = (pesoUnit * qtd).toFixed(1).replace('.', ',');
         return `| ${pesoStr}g (Total: ${pesoTotal}g)`;
      }
      return match;
    });
  }

  // --- PREENCHIMENTO DA LINHA ---
  aba.getRange(linha, COL_ID).setValue(id);
  
  const celulaFilamento = aba.getRange(linha, COL_FILAMENTO);
  celulaFilamento.setValue(textoInfo);
  celulaFilamento.setNote(notaTecnica); // Atualiza a nota

  aba.getRange(linha, COL_BICO).setValue(bico);

  if (qtd > 0 && pesoPeca > 0) {
    const pesoTotal = qtd * pesoPeca;
    aba.getRange(linha, COL_PESO_TOTAL).setValue(pesoTotal);
    
    // Verifica estoque em tempo real (Apenas alerta visual)
    if (!textoInfo.includes("MULTICORES") && textoInfo.includes("|")) {
       verificarEstoqueDisponivel(ss, textoInfo, pesoTotal);
    }
  } else {
    aba.getRange(linha, COL_PESO_TOTAL).clearContent();
  }
}

// --- HELPERS ---

function buscarProdutoInfoCompleto(aba, nome) {
  const dados = aba.getDataRange().getValues();
  const nomeAlvo = nome.toUpperCase();
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim().toUpperCase() === nomeAlvo) {
      return {
        dados: dados[i],
        linhaReal: i + 1
      };
    }
  }
  return null;
}

function verificarEstoqueDisponivel(ss, textoMesclado, pesoNecessario) {
  const partes = textoMesclado.split("|");
  if (partes.length < 3) return;

  const tipo  = partes[0].trim();
  const marca = partes[1].trim();
  const cor   = partes[2].trim();
  const abaEstoque = ss.getSheetByName('Estoque de Filamentos');
  if (!abaEstoque) return;
  
  const dados = abaEstoque.getDataRange().getValues();
  let qtdEstoque = 0;
  for (let i = 2; i < dados.length; i++) {
    if (String(dados[i][0]).trim() === tipo && 
        String(dados[i][1]).trim() === marca && 
        String(dados[i][2]).trim() === cor) {
       qtdEstoque = Number(dados[i][3]);
       break;
    }
  }
  
  if (pesoNecessario > qtdEstoque) {
    ss.toast(
      `⚠️ Estoque Baixo: ${tipo}/${cor}. Necessário: ${pesoNecessario}g, Tem: ${qtdEstoque}g`, 
      "Aviso de Estoque", 
      8
    );
  }
}