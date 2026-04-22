// ==========================================================
// API MOTOR - iKANBAN MESTRIA 360 (MULTI-TENANT V3)
// ==========================================================

const URL_HUB_CENTRAL = "https://script.google.com/macros/s/AKfycbw2iRhH5gUL14oTZpnZPhrE0jOrzhViZrItkJCeXxblV-IJsjIH05iYiaCALKacR7QG/exec";
const CONTA_SERVICO_PREFIXO = "acesso@"; 
const SENHA_SERVICO = "123456"; 

/**
 * 1. INJEÇÃO DE DEPENDÊNCIA (MULTI-TENANT)
 */
function obterBancoDados(clienteId) {
  if (!clienteId) throw new Error("Acesso negado: ID do banco de dados (Spreadsheet ID) não fornecido.");
  return SpreadsheetApp.openById(clienteId);
}

/**
 * 2. ROTEADOR DO MICROSSERVIÇO E SEGURANÇA
 */
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const acao = payload.acao || payload.action;
    const dados = payload.dados || {};
    const credenciais = payload.credenciais || {};
    const clienteId = credenciais.clienteId || "";

    // Rotas de Autenticação (Integração Hub)
    if (acao === "acessarModulo") {
      return responder(validarCredenciaisHub(dados.codigoEmpresa, dados.login, dados.senha));
    } else if (acao === "acessarViaToken") {
      return responder(validarTokenHubELocal(dados.codigoEmpresa, dados.token));
    } else {
      // Validação de Sessão para Rotas Protegidas
      const identidade = validarSessaoAtiva(credenciais.token, clienteId, credenciais.isTokenLocal);
      if (!identidade.sucesso) return responder(identidade);

      // Injeção de Identidade nos dados da requisição
      dados.usuarioLogado = identidade.dados.nome; 
      dados.login = identidade.dados.login;
      dados.clienteId = clienteId; 
      
      let resultado;
      // Rotas de Negócio (iKanban)
      if (acao === 'LER_DADOS') resultado = lerDados(dados, identidade.dados);
      else if (acao === 'NOVA_TAREFA') resultado = executarComLock(() => novaTarefa(dados));
      else if (acao === 'ATUALIZAR_STATUS') resultado = executarComLock(() => atualizarStatus(dados));
      else if (acao === 'EDITAR_TAREFA') resultado = executarComLock(() => editarTarefa(dados));
      else if (acao === 'EXCLUIR_TAREFA') resultado = executarComLock(() => excluirTarefa(dados));
      
      // Rotas de Administração (Equipe e Parâmetros)
      else if (acao === 'SALVAR_MEMBRO') resultado = executarComLock(() => salvarMembro(dados));
      else if (acao === 'EXCLUIR_MEMBRO') resultado = executarComLock(() => excluirMembro(dados));
      else if (acao === 'SALVAR_PARAMETRO') resultado = executarComLock(() => salvarParametro(dados));
      else if (acao === 'EXCLUIR_PARAMETRO') resultado = executarComLock(() => excluirParametro(dados));
      
      else resultado = { sucesso: false, erro: "Ação não mapeada no Motor Kanban v3." };

      return responder(resultado);
    }
  } catch (erro) { 
    return responder({ sucesso: false, erro: "Erro Crítico na API: " + erro.toString() }); 
  }
}

function responder(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * 3. INTEGRAÇÃO COM HUB E SEGURANÇA
 */
function validarCredenciaisHub(codigoEmpresa, login, senha) {
  try {
    const payloadHub = { acao: "login", credenciais: { usuario: login }, dados: { senha: senha, modulo: "iKanban", codigoEmpresa: codigoEmpresa } };
    const options = { method: "post", contentType: "application/json", payload: JSON.stringify(payloadHub), muteHttpExceptions: true };
    const response = UrlFetchApp.fetch(URL_HUB_CENTRAL, options);
    
    if (response.getResponseCode() !== 200) return { sucesso: false, erro: "Erro de comunicação com o Hub MestrIA." };

    const json = JSON.parse(response.getContentText());
    if (json.sucesso) {
      let idPlanilha = json.spreadsheet_id || json.dados.spreadsheet_id || json.dados.id_planilha_dados;
      if(!idPlanilha) return { sucesso: false, erro: "O Hub autenticou, mas não devolveu o ID da base de dados." };

      CacheService.getScriptCache().put(`SESS_${json.dados.token}`, JSON.stringify(json.dados), 14400); 
      return { sucesso: true, token: json.dados.token, clienteId: idPlanilha, isTokenLocal: false, dados: json.dados };
    }
    return json; 
  } catch (e) { return { sucesso: false, erro: "Falha de conexão: " + e.message }; }
}

function validarTokenHubELocal(codigoEmpresa, tokenLocal) {
  try {
    const loginServico = CONTA_SERVICO_PREFIXO + codigoEmpresa.toLowerCase() + ".com"; 
    const payloadHub = { acao: "login", credenciais: { usuario: loginServico }, dados: { senha: SENHA_SERVICO, modulo: "iKanban", codigoEmpresa: codigoEmpresa } };
    const options = { method: "post", contentType: "application/json", payload: JSON.stringify(payloadHub), muteHttpExceptions: true };
    const response = UrlFetchApp.fetch(URL_HUB_CENTRAL, options);
    const json = JSON.parse(response.getContentText());
    
    if (!json.sucesso) return { sucesso: false, erro: "Acesso de serviço negado pelo Hub." };
    
    let clienteId = json.spreadsheet_id || json.dados.spreadsheet_id || json.dados.id_planilha_dados;
    const ss = obterBancoDados(clienteId);
    
    // Validação estrita na aba 02_usuarios_core (Padrão MestrIA 360)
    const sheetCore = ss.getSheetByName("02_usuarios_core") || ss.getSheetByName("Equipe"); // Fallback se ainda não migrado
    const dadosCore = sheetCore.getDataRange().getValues();
    
    for (let i = 1; i < dadosCore.length; i++) {
      // Procura Token na coluna de login ou senha conforme mapeamento local
      const tokenLocalNaBase = String(dadosCore[i][1]).trim().toUpperCase(); 
      if (tokenLocalNaBase === String(tokenLocal).trim().toUpperCase() && String(dadosCore[i][6] || 'Ativo').trim().toUpperCase() === "ATIVO") {
        let userDados = { nome: String(dadosCore[i][0]).trim(), login: tokenLocal, perfil: String(dadosCore[i][3] || "User").trim(), areas: String(dadosCore[i][4] || "Todas").trim() };
        return { sucesso: true, token: tokenLocal, clienteId: clienteId, isTokenLocal: true, dados: userDados };
      }
    }
    return { sucesso: false, erro: "Token inválido ou inativo na base local." };
  } catch (e) { return { sucesso: false, erro: "Erro ao processar token: " + e.message }; }
}

function validarSessaoAtiva(token, clienteId, isTokenLocal) {
  if (!clienteId || !token) return { sucesso: false, erro: "Sessão inválida. Por favor, entre novamente." };
  
  if (!isTokenLocal) {
    const cachedUser = CacheService.getScriptCache().get(`SESS_${token}`);
    if (cachedUser) return { sucesso: true, dados: JSON.parse(cachedUser) };
    return { sucesso: false, erro: "Sessão expirada." };
  } else {
    const ss = obterBancoDados(clienteId);
    const sheetCore = ss.getSheetByName("02_usuarios_core") || ss.getSheetByName("Equipe");
    const dadosCore = sheetCore.getDataRange().getValues();
    for (let i = 1; i < dadosCore.length; i++) {
      if (String(dadosCore[i][1]).trim().toUpperCase() === String(token).trim().toUpperCase() && String(dadosCore[i][6] || 'Ativo').trim().toUpperCase() === "ATIVO") {
        return { sucesso: true, dados: { nome: String(dadosCore[i][0]).trim(), login: token, perfil: String(dadosCore[i][3] || "User").trim() } };
      }
    }
    return { sucesso: false, erro: "Sessão local revogada." };
  }
}

function executarComLock(funcaoEscrita) {
  const lock = LockService.getScriptLock();
  try { 
    lock.waitLock(30000); 
    return funcaoEscrita(); 
  } catch (e) { 
    return { sucesso: false, erro: "Falha de concorrência: " + e.message }; 
  } finally { 
    if(lock.hasLock()) lock.releaseLock(); 
  }
}

/**
 * 4. FUNÇÕES DE NEGÓCIO (CRUD KANBAN)
 */
function lerDados(dados, identidade) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const abaTarefas = ss.getSheetByName("Tarefas");
    const abaEquipe = ss.getSheetByName("Equipe");
    const abaParam = ss.getSheetByName("Parametros");
    const abaConfig = ss.getSheetByName("Config");

    const rawTarefas = abaTarefas.getDataRange().getDisplayValues();
    const tarefas = [];
    for (let i = 1; i < rawTarefas.length; i++) {
      if (!rawTarefas[i][0]) continue;
      tarefas.push({
        id: String(rawTarefas[i][0]),
        area: String(rawTarefas[i][1]),
        atividade: String(rawTarefas[i][2]),
        tarefa: String(rawTarefas[i][3]),
        data: String(rawTarefas[i][4]),
        hora: String(rawTarefas[i][5]),
        responsavel: String(rawTarefas[i][6]),
        status: String(rawTarefas[i][7]),
        observacao: String(rawTarefas[i][8]),
        executor: String(rawTarefas[i][9] || '')
      });
    }

    const equipe = [];
    const rawEquipe = abaEquipe.getDataRange().getDisplayValues();
    for (let i = 1; i < rawEquipe.length; i++) {
      if (!rawEquipe[i][0]) continue;
      equipe.push({
        nome: String(rawEquipe[i][0]),
        login: String(rawEquipe[i][1]),
        papel: String(rawEquipe[i][3]),
        areas: String(rawEquipe[i][4]),
        whatsapp: String(rawEquipe[i][5]),
        status: String(rawEquipe[i][6] || 'Ativo'),
        superior: String(rawEquipe[i][7] || '').trim()
      });
    }

    const areasConfig = [];
    const ativConfig = [];
    const rawParam = abaParam.getDataRange().getValues();
    for (let i = 1; i < rawParam.length; i++) {
      let tipo = String(rawParam[i][0]).trim();
      let nome = String(rawParam[i][1]).trim();
      if (tipo.toLowerCase().includes("área") || tipo.toLowerCase().includes("area")) areasConfig.push(nome);
      else if (tipo.toLowerCase().includes("atividade")) ativConfig.push(nome);
    }

    let nomeCliente = "";
    let limiteUsuarios = 10;
    const rawConfig = abaConfig.getDataRange().getValues();
    for (let i = 0; i < rawConfig.length; i++) {
        const chaveBruta = String(rawConfig[i][0] || '');
        if (String(chaveBruta).toLowerCase().includes("cliente")) nomeCliente = rawConfig[i][1];
        const chave = chaveBruta.toLowerCase().replace(/[^a-z0-9]/g, '');
        if (chave.includes('limiteusuario') || chave.includes('limiteequipe')) {
          limiteUsuarios = parseInt(rawConfig[i][1], 10) || 10;
        }
    }

    return { 
      sucesso: true, 
      tarefas: tarefas, 
      equipe: equipe, 
      areasConfig: areasConfig, 
      ativConfig: ativConfig, 
      nomeCliente: nomeCliente,
      limiteUsuarios: limiteUsuarios
    };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}

function novaTarefa(dados) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const aba = ss.getSheetByName("Tarefas");
    const t = dados.novaTarefa;
    const novoId = "TSK-" + new Date().getTime();
    
    // Mapeamento: ID, Area, Atividade, Tarefa, Data, Hora, Responsavel, Status, Observacao, Executor
    aba.appendRow([novoId, t.area, t.atividade, t.tarefa, t.data, t.hora, t.responsavel, "Não Iniciada", t.observacao, t.executor]);
    SpreadsheetApp.flush();
    
    return { sucesso: true, id: novoId, mensagem: "Tarefa criada." };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}

function atualizarStatus(dados) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const aba = ss.getSheetByName("Tarefas");
    const raw = aba.getDataRange().getValues();
    for (let i = 1; i < raw.length; i++) {
      if (String(raw[i][0]) === String(dados.idTarefa)) {
        aba.getRange(i + 1, 8).setValue(dados.status); // Índice 7 (Status)
        SpreadsheetApp.flush();
        return { sucesso: true, mensagem: "Status atualizado." };
      }
    }
    return { sucesso: false, erro: "Tarefa não encontrada." };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}

function editarTarefa(dados) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const aba = ss.getSheetByName("Tarefas");
    const t = dados.tarefaEditada;
    const raw = aba.getDataRange().getValues();
    for (let i = 1; i < raw.length; i++) {
      if (String(raw[i][0]) === String(t.id)) {
        aba.getRange(i + 1, 2, 1, 9).setValues([[
          t.area, t.atividade, t.tarefa, t.data, t.hora, t.responsavel, raw[i][7], t.observacao, t.executor
        ]]);
        SpreadsheetApp.flush();
        return { sucesso: true, mensagem: "Tarefa editada." };
      }
    }
    return { sucesso: false, erro: "Tarefa não encontrada." };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}

function excluirTarefa(dados) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const aba = ss.getSheetByName("Tarefas");
    const raw = aba.getDataRange().getValues();
    for (let i = 1; i < raw.length; i++) {
      if (String(raw[i][0]) === String(dados.idTarefa)) {
        aba.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { sucesso: true, mensagem: "Tarefa excluída." };
      }
    }
    return { sucesso: false, erro: "Tarefa não encontrada." };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}

function salvarMembro(dados) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const aba = ss.getSheetByName("Equipe");
    const m = dados.dados;
    const raw = aba.getDataRange().getValues();
    
    const superiorVal = (m.superior != null && m.superior !== undefined) ? String(m.superior).trim() : '';
    if (dados.acao === 'novo') {
      aba.appendRow([m.nome, m.login, m.senha, m.papel, m.areas, m.whatsapp, m.status, superiorVal]);
    } else {
      for (let i = 1; i < raw.length; i++) {
        if (String(raw[i][0]).trim().toLowerCase() === String(dados.nomeOriginal).trim().toLowerCase()) {
          aba.getRange(i + 1, 1, 1, 8).setValues([[m.nome, m.login, m.senha, m.papel, m.areas, m.whatsapp, m.status, superiorVal]]);
          break;
        }
      }
    }
    SpreadsheetApp.flush();
    return { sucesso: true, mensagem: "Equipe atualizada." };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}

function excluirMembro(dados) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const aba = ss.getSheetByName("Equipe");
    const raw = aba.getDataRange().getValues();
    for (let i = 1; i < raw.length; i++) {
      if (String(raw[i][0]).trim().toLowerCase() === String(dados.nome).trim().toLowerCase()) {
        aba.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { sucesso: true, mensagem: "Membro excluído." };
      }
    }
    return { sucesso: false, erro: "Membro não encontrado." };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}

function salvarParametro(dados) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const aba = ss.getSheetByName("Parametros");
    aba.appendRow([dados.tipo, dados.nome]);
    SpreadsheetApp.flush();
    return { sucesso: true, mensagem: "Parâmetro salvo." };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}

function excluirParametro(dados) {
  try {
    const ss = obterBancoDados(dados.clienteId);
    const aba = ss.getSheetByName("Parametros");
    const raw = aba.getDataRange().getValues();
    for (let i = 1; i < raw.length; i++) {
      if (String(raw[i][0]) === dados.tipo && String(raw[i][1]) === dados.nome) {
        aba.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { sucesso: true, mensagem: "Parâmetro removido." };
      }
    }
    return { sucesso: false, erro: "Parâmetro não encontrado." };
  } catch (e) { return { sucesso: false, erro: e.message }; }
}
