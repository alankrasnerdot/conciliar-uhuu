// ==========================================
// ADICIONADO: PONTE DE COMUNICAÇÃO PARA O GITHUB
// ==========================================
function doPost(e) {
  try {
    // Recebe os dados enviados via fetch pelo GitHub
    const requestData = JSON.parse(e.postData.contents);
    const funcaoTarget = requestData.functionName;
    const args = requestData.arguments || [];
    
    let resultado;
    
    // Mapeia de forma dinâmica as funções existentes no seu script
    if (funcaoTarget === "efetuarLogin") {
      resultado = efetuarLogin(args[0], args[1]);
    } else if (funcaoTarget === "getResumoGeral") {
      resultado = getResumoGeral();
    } else if (funcaoTarget === "getContasPendentes") {
      resultado = getContasPendentes();
    } else if (funcaoTarget === "getEventosByConta") {
      resultado = getEventosByConta(args[0]);
    } else if (funcaoTarget === "getPedidosByEventoIdAndConta") {
      resultado = getPedidosByEventoIdAndConta(args[0], args[1]);
    } else if (funcaoTarget === "getPedidosPorStatus") {
      resultado = getPedidosPorStatus(args[0]);
    } else if (funcaoTarget === "obterPedidosMesmoEnvio") {
      resultado = obterPedidosMesmoEnvio(args[0], args[1], args[2]);
    } else if (funcaoTarget === "salvarAjusteLote") {
      resultado = salvarAjusteLote(args[0], args[1], args[2], args[3], args[4]);
    } else if (funcaoTarget === "conciliarPedidos") {
      resultado = conciliarPedidos(args[0], args[1], args[2], args[3]);
    } else if (funcaoTarget === "criarNovoUsuario") {
      resultado = criarNovoUsuario(args[0], args[1], args[2], args[3], args[4]);
    } else {
      return ContentService.createTextOutput(JSON.stringify({ success: false, message: "Função não encontrada." }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    // Retorna a resposta para o GitHub Pages em formato JSON
    return ContentService.createTextOutput(JSON.stringify(resultado))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: "Erro na API do Apps Script: " + err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ==========================================
// FUNÇÕES ORIGINAIS SEGUIDAS SEM ALTERAÇÕES
// ==========================================
function doGet() {
  // Mantém a sua função de verificação do administrador intacta
  verificarEcriarAdmin(); 
  
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Conciliador Uhuu')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); 
      // A linha acima é a única necessária aqui para liberar o acesso dentro do Google Sites
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getPedidosSheet() {
  const idPlanilha = "1JGZ-FbayV2UeHwdUpRRyO1I9Z543dZLgS91czId5CB4";
  try {
    const ss = SpreadsheetApp.openById(idPlanilha);
    return ss;
  } catch(err) {
    throw new Error("Falha ao abrir a planilha. Detalhe: " + err.message);
  }
}

function verificarEcriarAdmin() {
  const ss = getPedidosSheet();
  let userSheet = ss.getSheetByName('Usuarios');
  
  if (!userSheet) {
    userSheet = ss.insertSheet('Usuarios');
    userSheet.appendRow(['Usuario', 'Senha', 'Email', 'Role']);
  }
  
  const values = userSheet.getDataRange().getValues();
  let adminExiste = false;
  
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === 'alan.krasner') {
      adminExiste = true;
      break;
    }
  }
  
  if (!adminExiste) {
    userSheet.appendRow(['alan.krasner', '123456', 'alan.krasner@uhuu.com', 'admin']);
  }
}

function efetuarLogin(usuario, senha) {
  try {
    const ss = getPedidosSheet();
    const sheet = ss.getSheetByName('Usuarios');
    if (!sheet) return { success: false, message: "Tabela de usuários não configurada." };
    
    const values = sheet.getDataRange().getValues();
    
    for (let i = 1; i < values.length; i++) {
      const uReg = String(values[i][0]).trim();
      const sReg = String(values[i][1]).trim();
      const emailReg = String(values[i][2]).trim();
      const roleReg = String(values[i][3]).trim();
      
      if (uReg === usuario && sReg === senha) {
        return {
          success: true,
          user: { usuario: uReg, email: emailReg, role: roleReg }
        };
      }
    }
    return { success: false, message: "Usuário ou senha inválidos." };
  } catch(e) {
    return { success: false, message: "Erro no processo de login: " + e.message };
  }
}

function criarNovoUsuario(currentUserRole, novoUsuario, novaSenha, novoEmail, novoRole) {
  if (currentUserRole !== 'admin') {
    return { success: false, message: "Acesso negado. Apenas administradores podem criar usuários." };
  }
  
  try {
    const ss = getPedidosSheet();
    const sheet = ss.getSheetByName('Usuarios');
    const values = sheet.getDataRange().getValues();
    
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === novoUsuario.trim()) {
        return { success: false, message: "Este nome de usuário já existe." };
      }
    }
    
    sheet.appendRow([novoUsuario.trim(), novaSenha.trim(), novoEmail.trim(), novoRole]);
    return { success: true, message: "Usuário " + novoUsuario + " criado com sucesso!" };
  } catch(e) {
    return { success: false, message: "Erro ao criar usuário: " + e.message };
  }
}

function normalizar(texto) {
  if (texto === null || texto === undefined) return '';
  return String(texto).toLowerCase().replace(/\s+/g, '').trim();
}

function tratarValorFinanceiro(valorRaw) {
  if (valorRaw === null || valorRaw === undefined) return 0;
  let str = String(valorRaw).trim();
  if (!str) return 0;
  str = str.replace('R$', '').trim();
  if (str.indexOf(',') !== -1 && str.indexOf('.') !== -1) {
    str = str.replace(/\./g, '').replace(',', '.');
  } else if (str.indexOf(',') !== -1) {
    str = str.replace(',', '.');
  }
  const num = parseFloat(str);
  return isNaN(num) ? 0 : num;
}

function getResumoGeral() {
  try {
    SpreadsheetApp.flush();
    const sheet = getPedidosSheet().getSheetByName('Pedido');
    const values = sheet.getDataRange().getValues();
    
    let totalPendentes = 0, valorPendentes = 0, contasPendentesSet = new Set();
    let totalValidacao = 0, valorValidacao = 0;
    let totalRecusados = 0, valorRecusados = 0;
    
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (row.length < 8) continue; 
      
      const status = normalizar(row[7]); 
      const valor = tratarValorFinanceiro(row[6]); 
      const conta = String(row[0] || '').trim();  
      
      if (status.indexOf('pendente') !== -1) {
        totalPendentes++;
        valorPendentes += valor;
        if (conta) contasPendentesSet.add(conta);
      } else if (status.indexOf('valida') !== -1) { 
        totalValidacao++;
        valorValidacao += valor;
      } else if (status.indexOf('recusa') !== -1) { 
        totalRecusados++;
        valorRecusados += valor;
      }
    }
    
    return {
      totalPedidosPendentes: totalPendentes,
      valorTotalPendente: valorPendentes,
      contasPendentes: contasPendentesSet.size,
      totalValidacao: totalValidacao,
      valorValidacao: valorValidacao,
      totalRecusados: totalRecusados,
      valorRecusados: valorRecusados,
      error: null
    };
  } catch (e) {
    return { totalPedidosPendentes: 0, valorTotalPendente: 0, contasPendentes: 0, totalValidacao: 0, valorValidacao: 0, totalRecusados: 0, valorRecusados: 0, error: e.message };
  }
}

function getContasPendentes() {
  try {
    const sheet = getPedidosSheet().getSheetByName('Pedido');
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return [];
    const contasMap = new Map();
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const status = normalizar(row[7]);
      if (status.indexOf('pendente') !== -1) {
        const conta = String(row[0] || '').trim();
        const evId = String(row[4] || '').trim();
        const valor = tratarValorFinanceiro(row[6]);
        if (conta) {
          if (!contasMap.has(conta)) {
            contasMap.set(conta, { totalValor: 0, eventos: new Set() });
          }
          const data = contasMap.get(conta);
          data.totalValor += valor;
          data.eventos.add(evId);
        }
      }
    }
    return Array.from(contasMap.entries()).map(([nome, data]) => ({
      Nome: nome, TotalValorPendente: data.totalValor, TotalEventosPendentes: data.eventos.size
    }));
  } catch (e) { return []; }
}

function getEventosByConta(contaNome) {
  try {
    const sheet = getPedidosSheet().getSheetByName('Pedido');
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return [];
    const eventosMap = new Map();
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const status = normalizar(row[7]);
      const conta = String(row[0] || '').trim();
      if (status.indexOf('pendente') !== -1 && conta === contaNome) {
        const evId = String(row[4] || '').trim();
        const evNome = String(row[3] || '').trim();
        const valor = tratarValorFinanceiro(row[6]);
        let dataFormatada = row[1];
        if (dataFormatada instanceof Date) {
          dataFormatada = Utilities.formatDate(dataFormatada, "GMT-3", 'dd/MM/yyyy');
        } else {
          dataFormatada = String(dataFormatada || '--/--/----').trim();
        }
        if (!eventosMap.has(evId)) {
          eventosMap.set(evId, {
            ID: evId, Nome: evNome, Data: dataFormatada, TotalValorPendente: 0, TotalPedidosPendentes: 0
          });
        }
        const evData = eventosMap.get(evId);
        evData.TotalValorPendente += valor;
        evData.TotalPedidosPendentes++;
      }
    }
    return Array.from(eventosMap.values());
  } catch (e) { return []; }
}

function getPedidosByEventoIdAndConta(eventoId, contaNome) {
  try {
    const sheet = getPedidosSheet().getSheetByName('Pedido');
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return [];
    const pedidosFiltrados = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const status = normalizar(row[7]);
      const conta = String(row[0] || '').trim();
      const evId = String(row[4] || '').trim();
      if (status.indexOf('pendente') !== -1 && conta === contaNome && evId === String(eventoId)) {
        pedidosFiltrados.push({
          ID: String(row[5]), Bilheteiro: String(row[2] || 'Não Informado'), Valor: tratarValorFinanceiro(row[6]) 
        });
      }
    }
    return pedidosFiltrados;
  } catch (e) { return []; }
}

function getPedidosPorStatus(statusFiltro) {
  try {
    const sheet = getPedidosSheet().getSheetByName('Pedido');
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return [];
    const filtrados = [];
    const alvo = normalizar(statusFiltro);
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const statusAtual = normalizar(row[7]);
      if (statusAtual.indexOf(alvo) !== -1) {
        filtrados.push({
          ID: String(row[5]), Conta: String(row[0] || 'Sem Conta'), EventoId: String(row[4] || ''), Evento: String(row[3] || 'Sem Evento'), Valor: tratarValorFinanceiro(row[6]), ComprovanteUrl: String(row[8] || ''), Observacao: String(row[9] || 'Nenhuma observação.') 
        });
      }
    }
    return filtrados;
  } catch (e) { return []; }
}

function obterPedidosMesmoEnvio(comprovanteUrl, statusOrigem, pedidoIdReferencia) {
  try {
    const sheet = getPedidosSheet().getSheetByName('Pedido');
    const values = sheet.getDataRange().getValues();
    const pedidosGrupo = [];
    const alvo = normalizar(statusOrigem);
    if (comprovanteUrl && comprovanteUrl.trim() !== "") {
      for (let i = 1; i < values.length; i++) {
        const row = values[i];
        const statusAtual = normalizar(row[7]);
        const compUrl = String(row[8] || '');
        if (statusAtual.indexOf(alvo) !== -1 && compUrl === comprovanteUrl) {
          pedidosGrupo.push({
            ID: String(row[5]), Bilheteiro: String(row[2] || 'Não Informado'), Valor: tratarValorFinanceiro(row[6])
          });
        }
      }
    }
    if (pedidosGrupo.length === 0 && pedidoIdReferencia) {
      for (let i = 1; i < values.length; i++) {
        const row = values[i];
        const idAtual = String(row[5]);
        if (idAtual === String(pedidoIdReferencia)) {
          pedidosGrupo.push({
            ID: idAtual, Bilheteiro: String(row[2] || 'Não Informado'), Valor: tratarValorFinanceiro(row[6])
          });
          break;
        }
      }
    }
    return pedidosGrupo;
  } catch (e) { return []; }
}

function salvarAjusteLote(pedidosAtuaisIds, todosIdsOrigem, comprovanteBase64, filename, observacao) {
  if (!comprovanteBase64 || !filename) {
    return { success: false, message: 'Erro crítico: O anexo do novo comprovante é obrigatório.' };
  }
  try {
    const sheet = getPedidosSheet().getSheetByName('Pedido');
    const values = sheet.getDataRange().getValues();
    let fileUrl = '';
    
    const splitData = comprovanteBase64.split(',');
    const actualData = splitData.length > 1 ? splitData[1] : splitData[0];
    const blob = Utilities.newBlob(Utilities.base64Decode(actualData), 'application/octet-stream', filename);
    let folder;
    const folders = DriveApp.getFoldersByName('ComprovantesConciliacao');
    folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('ComprovantesConciliacao');
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fileUrl = file.getUrl();
    
    let alterados = 0;
    for (let i = 1; i < values.length; i++) {
      const currentId = String(values[i][5]);
      const linhaPlanilha = i + 1;
      
      if (todosIdsOrigem.includes(currentId)) {
        if (pedidosAtuaisIds.includes(currentId)) {
          sheet.getRange(linhaPlanilha, 8).setValue('Em Validação');
          sheet.getRange(linhaPlanilha, 9).setValue(fileUrl);
          sheet.getRange(linhaPlanilha, 10).setValue(observacao);
          alterados++;
        }
      }
    }
    return { success: true, message: 'Envio updated com sucesso!' };
  } catch (err) { return { success: false, message: err.message }; }
}

function conciliarPedidos(pedidoIds, comprovanteBase64, filename, observacao) {
  if (!comprovanteBase64 || !filename) {
    return { success: false, message: 'Erro crítico: O anexo do comprovante é obrigatório.' };
  }
  try {
    const sheet = getPedidosSheet().getSheetByName('Pedido');
    const values = sheet.getDataRange().getValues();
    const stringPedidoIds = pedidoIds.map(String);
    let fileUrl = '';
    
    const splitData = comprovanteBase64.split(',');
    const actualData = splitData.length > 1 ? splitData[1] : splitData[0];
    const blob = Utilities.newBlob(Utilities.base64Decode(actualData), 'application/octet-stream', filename);
    let folder;
    const folders = DriveApp.getFoldersByName('ComprovantesConciliacao');
    folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('ComprovantesConciliacao');
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fileUrl = file.getUrl();
    
    let linhasMarcadas = 0;
    for (let i = 1; i < values.length; i++) {
      const currentPedidoId = String(values[i][5]); 
      if (stringPedidoIds.includes(currentPedidoId)) {
        const linhaPlanilha = i + 1;
        sheet.getRange(linhaPlanilha, 8).setValue('Em Validação'); 
        sheet.getRange(linhaPlanilha, 9).setValue(fileUrl);        
        sheet.getRange(linhaPlanilha, 10).setValue(observacao);     
        linhasMarcadas++;
      }
    }
    return { success: true, message: 'Enviado para validação com sucesso!' };
  } catch (err) { return { success: false, message: err.message }; }
}