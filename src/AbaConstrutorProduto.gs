/**
 * MÓDULO: AbaConstrutora.gs
*/

function handleConstrutor_Principal(aba, linha, coluna) {
  const COL_NOME  = 1;   // A
  const COL_ID    = 2;   // B
  const COL_MULTI = 3;   // C
  const COL_PESO  = 4;   // D
  const COL_TIPO  = 5;   // E
  const COL_MARCA = 6;   // F
  const COL_COR   = 7;   // G
  const COL_BICO  = 8;   // H
  const COL_TEMPO = 9;   // I
  const COL_FINAL = 13;  // M

if (coluna === COL_NOME) {
    const nome = String(aba.getRange(linha, COL_NOME).getValue() || "").trim();
    const idPai = aba.getRange(linha, COL_ID).getValue();
    
    // --- SE APAGOU O NOME (DELETAR PRODUTO) ---
    if (!nome) {
      
      // 1. MEDIR O TAMANHO DO PRODUTO (Para não pegar o de baixo)
      let linhasDoProduto = 1;
      
      if (idPai) {
         // Olha para as linhas de baixo para ver até onde vai esse mesmo ID
         for (let i = 1; i <= 30; i++) {
            const idProxima = aba.getRange(linha + i, 2).getValue();
            if (String(idProxima).trim() === String(idPai).trim() && String(idProxima).trim() !== "") {
               linhasDoProduto++;
            } else {
               break; 
            }
         }
      }

      // 2. DESFAZ A MESCLAGEM CIRÚRGICA
      try {
        if (linhasDoProduto > 0) {
           aba.getRange(linha, 9, linhasDoProduto, 3).breakApart();
        }
      } catch (e) {}

      // 3. LIMPEZA
      aba.getRange(linha, 1, 1, COL_FINAL).clearContent().clearDataValidations();
      if (idPai !== "") {
        limparCoresExtrasPorID(aba, linha, idPai, 0);
      }
      return;
    }
    
    handleConstrutor_GerarID_Interno(aba, linha, nome);
  } 
  else if (coluna === COL_MULTI) {
    handleConstrutor_GerenciarLinhas_Inteligente(aba, linha, coluna);
  }
  else if (coluna === COL_PESO) {
    // --- TRAVA DE SEGURANÇA 
    // Verifica se já existe um ID na coluna B.
    // Sem ID, não existe produto, logo não pode haver peso.
    const idVerificacao = String(aba.getRange(linha, 2).getValue()).trim();
    
    if (!idVerificacao) {
       SpreadsheetApp.getUi().alert("⚠️ Ordem Incorreta!\n\nPor favor, digite o NOME do produto (Coluna A) para gerar o ID antes de informar o peso.");
       aba.getRange(linha, coluna).clearContent(); // Apaga o peso digitado
       return; // Para o script aqui
    }
    // ------------------------------------------

    handleFilamentoProduto(aba, linha, coluna);
    calcularCustoLinha(aba, linha);
  }
  else if (coluna === COL_TIPO) {
    handleSelecionarMarca(aba, linha, coluna);
  }
  else if (coluna === COL_MARCA) {
    handleSelecionarCor(aba, linha, coluna);
    handleLiberarBicos(aba, linha, COL_BICO);
  }
  else if (coluna === COL_COR) {
    handleConstrutor_BuscarMaiorCusto(aba, linha);
  }
  else if (coluna === COL_TEMPO) {
    const tempo = aba.getRange(linha, COL_TEMPO).getValue();
    if (tempo > 0) {
      handleConstrutor_MargemPadrao(aba, linha);
      handleConstrutor_LiberarTaxaExtra(aba, linha);
    }
  }
}

// --- FUNÇÕES DE FILTRO E VALIDAÇÃO ---

function handleFilamentoProduto(aba, linha, coluna) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaCad = ss.getSheetByName('Cadastro de Filamentos');
  const dados = abaCad.getDataRange().getValues();
  const tiposSet = new Set();
  for (let i = 1; i < dados.length; i++) if (dados[i][2]) tiposSet.add(dados[i][2].toString().trim());
  const tipos = Array.from(tiposSet).sort();
  if (tipos.length > 0) {
    const regra = SpreadsheetApp.newDataValidation().requireValueInList(tipos, true).setAllowInvalid(false).build();
    aba.getRange(linha, 5).setDataValidation(regra);
  }
}

function handleSelecionarMarca(aba, linha, coluna) {
  const tipoSel = String(aba.getRange(linha, 5).getValue()).trim();
  const marcaAtual = String(aba.getRange(linha, 6).getValue()).trim();
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaCad = ss.getSheetByName('Cadastro de Filamentos');
  const dados = abaCad.getDataRange().getValues();
  const marcasSet = new Set();
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][2]).trim() === tipoSel) {
      marcasSet.add(dados[i][3].toString().trim());
    }
  }

  const marcasPermitidas = Array.from(marcasSet).sort();

  if (marcaAtual && !marcasPermitidas.includes(marcaAtual)) {
    aba.getRange(linha, 6).clearContent();
    aba.getRange(linha, 7).clearContent();
    aba.getRange(linha, 12, 1, 2).clearContent();
  }

  if (marcasPermitidas.length > 0) {
    const regra = SpreadsheetApp.newDataValidation().requireValueInList(marcasPermitidas, true).setAllowInvalid(false).build();
    aba.getRange(linha, 6).setDataValidation(regra);
  }
}

function handleSelecionarCor(aba, linha, coluna) {
  const tipoSel = String(aba.getRange(linha, 5).getValue()).trim();
  const marcaSel = String(aba.getRange(linha, 6).getValue()).trim();
  const corAtual = String(aba.getRange(linha, 7).getValue()).trim();
  
  if (!tipoSel || !marcaSel) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaCad = ss.getSheetByName('Cadastro de Filamentos');
  const dados = abaCad.getDataRange().getValues();
  const coresSet = new Set();

  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][2]).trim() === tipoSel && String(dados[i][3]).trim() === marcaSel) {
      coresSet.add(dados[i][4].toString().trim());
    }
  }

  const coresPermitidas = Array.from(coresSet).sort();

  if (corAtual && !coresPermitidas.includes(corAtual)) {
    aba.getRange(linha, 7).clearContent();
    aba.getRange(linha, 12, 1, 2).clearContent();
  }

  if (coresPermitidas.length > 0) {
    const regra = SpreadsheetApp.newDataValidation().requireValueInList(coresPermitidas, true).setAllowInvalid(false).build();
    aba.getRange(linha, 7).setDataValidation(regra);
  }
}

// --- LOGICA DE CUSTO ---

function handleConstrutor_BuscarMaiorCusto(aba, linha) {
  const tipo = String(aba.getRange(linha, 5).getValue()).trim();
  const marca = String(aba.getRange(linha, 6).getValue()).trim();
  const cor = String(aba.getRange(linha, 7).getValue()).trim();
  if (!tipo || !marca || !cor) return;
  const abaCad = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Cadastro de Filamentos');
  const dados = abaCad.getDataRange().getValues();
  let maiorCustoGrama = 0;
  let encontrou = false;
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][2]).trim() === tipo && String(dados[i][3]).trim() === marca && String(dados[i][4]).trim() === cor) {
      const custoAtual = Number(dados[i][8]);
      if (!isNaN(custoAtual) && custoAtual > maiorCustoGrama) {
        maiorCustoGrama = custoAtual;
        encontrou = true;
      }
    }
  }
  if (encontrou) {
    aba.getRange(linha, 13).setValue(maiorCustoGrama);
    calcularCustoLinha(aba, linha);
  }
}

// =============================================================
// FUNÇÃO DE GERENCIAMENTO DE LINHAS
// =============================================================
function handleConstrutor_GerenciarLinhas_Inteligente(aba, linha, coluna) {
  const celulaPai = aba.getRange(linha, coluna);
  const valor = String(celulaPai.getValue()).trim();
  const idPai = String(aba.getRange(linha, 2).getValue()).trim();

  // 1. TAMANHO DO PRODUTO
  let linhasDoProdutoAtual = 0;
  for (let i = 0; i < 30; i++) {
    const idLinha = aba.getRange(linha + i, 2).getValue();
    if (String(idLinha).trim() === String(idPai).trim() && String(idPai).trim() !== "") {
      linhasDoProdutoAtual++;
    } else {
      break; 
    }
  }
  if (linhasDoProdutoAtual < 1) linhasDoProdutoAtual = 1;

  // 2. LIMPEZA CIRÚRGICA
  aba.getRange(linha, 9, linhasDoProdutoAtual, 3).breakApart();

  // 3. LÓGICA DE ALTERAÇÃO
  if (valor === "Não" || valor === "") {
    limparCoresExtrasPorID(aba, linha, idPai, 1);
    aplicarValidacaoMulticor(celulaPai, false);
    return;
  }
  
  if (valor === "Cor 1") return;

  const numCoresDesejado = parseInt(valor);
  if (isNaN(numCoresDesejado)) return;

  aplicarValidacaoMulticor(celulaPai, true);
  celulaPai.setValue("Cor 1");

  const coresAtuais = contarCoresExistentes(aba, idPai);
  if (numCoresDesejado > coresAtuais) {
    for (let i = coresAtuais + 1; i <= numCoresDesejado; i++) {
      const linhaAlvo = linha + (i - 1);
      const idAlvo = aba.getRange(linhaAlvo, 2).getValue();
      if (idAlvo && String(idAlvo).trim() !== String(idPai).trim()) {
        SpreadsheetApp.getUi().alert("⚠️ Espaço insuficiente! Insira linhas vazias antes de aumentar as cores.");
        return;
      }

      aba.getRange(linhaAlvo, 2).setValue(idPai);
      aba.getRange(linhaAlvo, 3).setValue("Cor " + i).clearDataValidations();
    }
  } 
  else if (numCoresDesejado < coresAtuais) {
    limparCoresExtrasPorID(aba, linha, idPai, numCoresDesejado);
  }

  // 4. NOVA MESCLAGEM
  if (numCoresDesejado > 1) {
    aba.getRange(linha, 9, numCoresDesejado, 1).merge().setVerticalAlignment("middle");
    aba.getRange(linha, 10, numCoresDesejado, 1).merge().setVerticalAlignment("middle");
    aba.getRange(linha, 11, numCoresDesejado, 1).merge().setVerticalAlignment("middle");
  }
}

function calcularCustoLinha(aba, linha) {
  const peso = Number(aba.getRange(linha, 4).getValue()) || 0;
  const custoG = Number(aba.getRange(linha, 13).getValue()) || 0;
  if (peso > 0 && custoG > 0) {
    aba.getRange(linha, 12).setValue(Math.round((peso * custoG) * 100) / 100);
  }
}

function aplicarValidacaoMulticor(range, incluirCor1) {
  let opcoes = ["Não", "2 cores", "3 cores", "4 cores", "5 cores", "6 cores", "7 cores", "8 cores", "9 cores", "10 cores", "11 cores", "12 cores", "13 cores", "14 cores", "15 cores", "16 cores"];
  if (incluirCor1) opcoes.unshift("Cor 1");
  range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(opcoes, true).setAllowInvalid(true).build());
}

function limparCoresExtrasPorID(aba, linhaOriginal, id, manterAte) {
  const ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 2) return;
  const dados = aba.getRange(1, 2, ultimaLinha, 2).getValues();
  for (let i = ultimaLinha; i > 0; i--) {
    if (i === linhaOriginal) continue;
    if (String(dados[i-1][0]).trim() === String(id).trim() && String(dados[i-1][1]).trim().startsWith("Cor ")) {
      const numCor = parseInt(String(dados[i-1][1]).replace("Cor ", ""));
      if (numCor > manterAte || manterAte === 0) aba.getRange(i, 1, 1, 13).clearContent().clearDataValidations();
    }
  }
}

function handleConstrutor_GerarID_Interno(aba, linha, nome) {
  const celulaID = aba.getRange(linha, 2);
  if (verificarNomeDuplicado(aba, nome, linha)) {
    SpreadsheetApp.getUi().alert("❌ Nome duplicado!");
    aba.getRange(linha, 1).clearContent();
    return;
  }
  if (!celulaID.getValue()) {
    const nomeNorm = nome.toUpperCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^A-Z0-9]/g, "");
    if (nomeNorm.length >= 3) {
      celulaID.setValue(gerarIDSequencial(aba, nomeNorm.substring(0, 3), linha));
    }
  }
  const celulaMulti = aba.getRange(linha, 3);
  aplicarValidacaoMulticor(celulaMulti, false);
  if (celulaMulti.getValue() === "") celulaMulti.setValue("Não");
}

function handleConstrutor_MargemPadrao(aba, linha) {
  const celMargem = aba.getRange(linha, 10);
  if (celMargem.getValue() !== "") return;
  const abaTaxas = aba.getParent().getSheetByName('Taxas e Formas de Pagamento');
  if (abaTaxas) celMargem.setValue(abaTaxas.getRange('C21').getValue());
}

function handleConstrutor_LiberarTaxaExtra(aba, linha) {
  const cel = aba.getRange(linha, 11);
  cel.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Sim', 'Não'], true).build());
  if (cel.getValue() === "") cel.setValue('Não');
}

function handleLiberarBicos(aba, linha, colBico) {
  aba.getRange(linha, colBico).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['0.2', '0.4', '0.6', '0.8', '1.0'], true).build());
  if (aba.getRange(linha, colBico).getValue() === "") aba.getRange(linha, colBico).setValue("0.4");
}

function contarCoresExistentes(aba, id) {
  const lastRow = aba.getLastRow();
  if (lastRow < 2) return 0;
  const dados = aba.getRange(2, 2, lastRow - 1, 1).getValues();
  let contador = 0;
  for (let i = 0; i < dados.length; i++) if (String(dados[i][0]).trim() === String(id).trim()) contador++;
  return contador;
}

// =============================================================
// FUNÇÕES AUXILIARES DE ID E VALIDAÇÃO 
// =============================================================

function gerarIDSequencial(abaConstrutor, prefixo, linhaAtual) {
  const ss = abaConstrutor.getParent();
  const abaInfo = ss.getSheetByName('Informações do Produto');
  const numerosEmUso = new Set();
  const lastRowConst = abaConstrutor.getLastRow();
  if (lastRowConst >= 2) {
    const dadosConst = abaConstrutor.getRange(2, 2, lastRowConst - 1, 1).getValues();
    for (let i = 0; i < dadosConst.length; i++) {
      if ((i + 2) === linhaAtual) continue;
      const id = String(dadosConst[i][0]).trim();
      if (id.startsWith(prefixo)) {
        const num = parseInt(id.slice(3), 10);
        if (!isNaN(num)) numerosEmUso.add(num);
      }
    }
  }

  if (abaInfo) {
    const lastRowInfo = abaInfo.getLastRow();
    if (lastRowInfo >= 2) {
      const dadosInfo = abaInfo.getRange(2, 2, lastRowInfo - 1, 1).getValues();
      for (let i = 0; i < dadosInfo.length; i++) {
        const id = String(dadosInfo[i][0]).trim();
        if (id.startsWith(prefixo)) {
          const num = parseInt(id.slice(3), 10);
          if (!isNaN(num)) numerosEmUso.add(num);
        }
      }
    }
  }

  let contador = 1;
  while (true) {
    if (!numerosEmUso.has(contador)) {
      return prefixo + contador.toString().padStart(3, "0");
    }
    contador++;
    if (contador > 9999) return prefixo + "ERR"; 
  }
}

function verificarNomeDuplicado(abaConstrutor, nome, linhaAtual) {
  const nomeAlvo = nome.trim().toUpperCase();
  const ss = abaConstrutor.getParent();
  const abaInfo = ss.getSheetByName('Informações do Produto');
  const lastRowConst = abaConstrutor.getLastRow();
  if (lastRowConst >= 2) {
    const dadosConst = abaConstrutor.getRange(2, 1, lastRowConst - 1, 1).getValues();
    for (let i = 0; i < dadosConst.length; i++) {
      if ((i + 2) === linhaAtual) continue;
      if (String(dadosConst[i][0]).trim().toUpperCase() === nomeAlvo) return true;
    }
  }

  if (abaInfo) {
    const lastRowInfo = abaInfo.getLastRow();
    if (lastRowInfo >= 2) {
      const dadosInfo = abaInfo.getRange(2, 1, lastRowInfo - 1, 1).getValues();
      for (let i = 0; i < dadosInfo.length; i++) {
        if (String(dadosInfo[i][0]).trim().toUpperCase() === nomeAlvo) return true;
      }
    }
  }

  return false;
}