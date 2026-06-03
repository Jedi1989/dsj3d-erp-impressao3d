// ======================================================================
//  MÓDULO: AlertaPoupUp.gs
//  Central de alertas com proteção contra duplicados
// ======================================================================

// Tempo mínimo entre alertas iguais (em milissegundos)
var TEMPO_MINIMO_ALERTA_MS = 5000; // 5 segundos


function mostrarAlertaUnico(chave, mensagem) {
  const props = PropertiesService.getScriptProperties();
  const agora = Date.now();

  let ultima = null;
  try {
    const raw = props.getProperty('LAST_ALERT');
    if (raw) ultima = JSON.parse(raw);
  } catch (e) {
    // Se der erro ao ler JSON, ignora e segue
  }

  // Se a chave for igual e foi há menos de TEMPO_MINIMO_ALERTA_MS, não mostra de novo
  if (ultima && ultima.key === chave && (agora - ultima.time) < TEMPO_MINIMO_ALERTA_MS) {
    return;
  }

  SpreadsheetApp.getUi().alert(mensagem);

  props.setProperty(
    'LAST_ALERT',
    JSON.stringify({ key: chave, time: agora })
  );
}


// Alerta simples, sem proteção contra duplicados (se precisar)
function mostrarAlertaSimples(mensagem) {
  SpreadsheetApp.getUi().alert(mensagem);
}


// Limpa cache de alertas (para debug se quiser)
function limparCacheAlertas() {
  PropertiesService.getScriptProperties().deleteProperty('LAST_ALERT');
}
