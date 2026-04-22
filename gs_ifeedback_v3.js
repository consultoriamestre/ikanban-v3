// ==========================================
// CÓDIGO.GS - MOTOR CORE V3 (LOCAL DO CLIENTE)
// ==========================================

// URL REAL DO HUB INTEGRADOR
const URL_HUB_CENTRAL = "https://script.google.com/macros/s/AKfycbw2iRhH5gUL14oTZpnZPhrE0jOrzhViZrItkJCeXxblV-IJsjIH05iYiaCALKacR7QG/exec";
const CONTA_SERVICO_PREFIXO = "acesso@"; 
const SENHA_SERVICO = "123456"; 

// ==========================================
// 1. INJEÇÃO DE DEPENDÊNCIA (MULTI-TENANT)
// ==========================================
function obterBancoDados(clienteId) {
  if (!clienteId) throw new Error("Acesso negado: ID do banco de dados (Spreadsheet ID) não fornecido pelo Hub.");
  return SpreadsheetApp.openById(clienteId);
}

// ==========================================
// 2. ROTEADOR DO MICROSSERVIÇO E SEGURANÇA
// ==========================================
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const acao = payload.acao || payload.action;
    const dados = payload.dados || {};
    const credenciais = payload.credenciais || {};
    const clienteId = credenciais.clienteId || "";

    if (acao === "acessarModulo") {
      return ContentService.createTextOutput(JSON.stringify(validarCredenciaisHub(dados.codigoEmpresa, dados.login, dados.senha))).setMimeType(ContentService.MimeType.JSON);
    } else if (acao === "acessarViaToken") {
      return ContentService.createTextOutput(JSON.stringify(validarTokenHubELocal(dados.codigoEmpresa, dados.token))).setMimeType(ContentService.MimeType.JSON);
    } else {
      const identidade = validarSessaoAtiva(credenciais.token, clienteId, credenciais.isTokenLocal);
      if (!identidade.sucesso) return ContentService.createTextOutput(JSON.stringify(identidade)).setMimeType(ContentService.MimeType.JSON);

      dados.usuarioLogado = identidade.dados.nome; 
      dados.login = identidade.dados.login;
      dados.clienteId = clienteId; 
      
      let resultado;
      if (acao === 'carregarDadosBase') resultado = carregarDadosBase(dados, identidade.dados);
      else if (acao === 'listarMetasAtivas') resultado = listarMetasAtivas(dados);
      else if (acao === 'listarResultados') resultado = listarResultados(dados);
      else if (acao === 'listarMarcos') resultado = listarMarcos(dados);
      else if (acao === 'getMotorEvolucao') resultado = getMotorEvolucao(dados);
      else if (acao === 'getResumoPerformanceVendedor') resultado = getResumoPerformanceVendedor(dados);
      else if (acao === 'listarAcompanhamento') resultado = listarAcompanhamento(dados);
      else if (acao === 'listarCadastros') resultado = listarCadastros(dados, identidade.dados);
      else if (acao === 'listarNomesUsuarios') resultado = listarNomesUsuarios(dados);
      
      else if (acao === 'salvarMeta') resultado = executarComLock(() => salvarMeta(dados));
      else if (acao === 'editarMeta') resultado = executarComLock(() => editarMeta(dados));
      else if (acao === 'salvarResultadoDiario') resultado = executarComLock(() => salvarResultadoDiario(dados));
      else if (acao === 'editarResultado') resultado = executarComLock(() => editarResultado(dados));
      else if (acao === 'salvarMarco') resultado = executarComLock(() => salvarMarco(dados));
      else if (acao === 'editarMarco') resultado = executarComLock(() => editarMarco(dados));
      else if (acao === 'adicionarTarefa') resultado = executarComLock(() => adicionarTarefa(dados));
      else if (acao === 'mudarStatusTarefa') resultado = executarComLock(() => mudarStatusTarefa(dados));
      else if (acao === 'adicionarEvolucaoMarco') resultado = executarComLock(() => adicionarEvolucaoMarco(dados));
      else if (acao === 'encerrarMarco') resultado = executarComLock(() => encerrarMarco(dados));
      else if (acao === 'salvarCadastro') resultado = executarComLock(() => salvarCadastro(dados, identidade.dados));
      else if (acao === 'editarCadastro') resultado = executarComLock(() => editarCadastro(dados, identidade.dados));
      else if (acao === 'mudarStatusCadastro') resultado = executarComLock(() => mudarStatusCadastro(dados, identidade.dados));

      else if (acao === 'listarCatalogoAdmin') resultado = listarCatalogoAdmin(dados);
      else if (acao === 'salvarItemCatalogo') resultado = executarComLock(() => salvarItemCatalogo(dados, identidade.dados));
      else if (acao === 'excluirItemCatalogo') resultado = executarComLock(() => excluirItemCatalogo(dados, identidade.dados));
      else if (acao === 'mudarStatusItemCatalogo') resultado = executarComLock(() => mudarStatusItemCatalogo(dados, identidade.dados));
      else if (acao === 'excluirMetaAtribuida') resultado = executarComLock(() => excluirMetaAtribuida(dados, identidade.dados));
      
      else resultado = { sucesso: false, erro: "Ação não mapeada no Motor Core v3." };

      return ContentService.createTextOutput(JSON.stringify(resultado)).setMimeType(ContentService.MimeType.JSON);
    }
  } catch (erro) { return ContentService.createTextOutput(JSON.stringify({ sucesso: false, erro: erro.toString() })).setMimeType(ContentService.MimeType.JSON); }
}

// ==========================================
// 3. INTEGRAÇÃO COM HUB, AUTENTICAÇÃO E JIT
// ==========================================
function validarCredenciaisHub(codigoEmpresa, login, senha) {
  try {
    const payloadHub = { acao: "login", credenciais: { usuario: login }, dados: { senha: senha, modulo: "iFeedback", codigoEmpresa: codigoEmpresa } };
    const options = { method: "post", contentType: "application/json", payload: JSON.stringify(payloadHub), muteHttpExceptions: true };
    const response = UrlFetchApp.fetch(URL_HUB_CENTRAL, options);
    const codigoHTTP = response.getResponseCode();
    
    if (codigoHTTP !== 200 && codigoHTTP !== 201) return { sucesso: false, erro: `Hub retornou HTTP ${codigoHTTP}.` };

    try {
      const json = JSON.parse(response.getContentText());
      if (json.sucesso) {
        let idPlanilha = json.spreadsheet_id || json.dados.spreadsheet_id || json.dados.id_planilha_dados;
        if(!idPlanilha) return { sucesso: false, erro: "O Hub autenticou, mas não devolveu o ID da planilha." };

        let nomeHub = json.dados.nome || "";
        let loginHub = json.dados.usuario || login;
        
        json.dados.funcao = json.dados.perfil || "User"; 
        json.dados.lojas = "TODAS";
        json.dados.gestor = "";

        // PROVISIONAMENTO JIT E SINCRONISMO (01_Cadastros e 05_Configs)
        try {
            const ss = SpreadsheetApp.openById(idPlanilha);
            
            if (json.dados.limite_colabs) {
                let sheetConfigs = ss.getSheetByName("05_Configs");
                if (sheetConfigs) {
                    let dConf = sheetConfigs.getDataRange().getValues();
                    let achou = false;
                    for(let i=0; i<dConf.length; i++) {
                        if(dConf[i][0] === "Limite_Usuarios") {
                            sheetConfigs.getRange(i+1, 2).setValue(json.dados.limite_colabs);
                            achou = true; break;
                        }
                    }
                    if(!achou) sheetConfigs.appendRow(["Limite_Usuarios", json.dados.limite_colabs]);
                }
            }

            const sheetCad = ss.getSheetByName("01_Cadastros");
            if (sheetCad) {
                const dadosCad = sheetCad.getDataRange().getValues();
                let encontrou = false;
                for (let i = 1; i < dadosCad.length; i++) {
                    let nomeLocal = String(dadosCad[i][1]).trim().toUpperCase();
                    let loginLocal = String(dadosCad[i][6]).trim().toUpperCase();

                    if ((loginLocal && loginLocal === loginHub.toUpperCase()) || (nomeLocal && (nomeLocal === loginHub.toUpperCase() || nomeLocal === nomeHub.toUpperCase()))) {
                        json.dados.funcao = String(dadosCad[i][7] || json.dados.funcao).trim();
                        json.dados.lojas = String(dadosCad[i][2]).trim();
                        json.dados.gestor = String(dadosCad[i][3]).trim();
                        
                        if (json.dados.perfil && String(dadosCad[i][7]).trim().toUpperCase() !== String(json.dados.perfil).trim().toUpperCase()) {
                             sheetCad.getRange(i+1, 8).setValue(json.dados.perfil); json.dados.funcao = json.dados.perfil;
                        }
                        encontrou = true; break;
                    }
                }
                
                if (!encontrou) {
                    if (loginHub.includes("master") || loginHub === "marceloda") { json.dados.funcao = "Owner"; } 
                    else if (!loginHub.includes("acesso@")) {
                        let maxId = 0;
                        for (let i = 1; i < dadosCad.length; i++) { let id = parseInt(dadosCad[i][0]) || 0; if (id > maxId) maxId = id; }
                        sheetCad.appendRow([maxId + 1, nomeHub, "TODAS", "", "Ativo", "SIM", loginHub, json.dados.funcao]);
                        SpreadsheetApp.flush();
                    }
                }
            }
        } catch(e) {}

        CacheService.getScriptCache().put(`SESS_${json.dados.token}`, JSON.stringify(json.dados), 14400); 
        return { sucesso: true, token: json.dados.token, clienteId: idPlanilha, isTokenLocal: false, dados: json.dados };
      }
      return json; 
    } catch(eParse) { return { sucesso: false, erro: "O Hub não retornou JSON válido." }; }
  } catch (e) { return { sucesso: false, erro: "Erro na chamada do Hub: " + e.message }; }
}

function validarTokenHubELocal(codigoEmpresa, tokenLocal) {
  try {
    const loginServico = CONTA_SERVICO_PREFIXO + codigoEmpresa.toLowerCase() + ".com"; 
    const payloadHub = { acao: "login", credenciais: { usuario: loginServico }, dados: { senha: SENHA_SERVICO, modulo: "iFeedback", codigoEmpresa: codigoEmpresa } };
    const options = { method: "post", contentType: "application/json", payload: JSON.stringify(payloadHub), muteHttpExceptions: true };
    const response = UrlFetchApp.fetch(URL_HUB_CENTRAL, options);
    
    let json;
    try { json = JSON.parse(response.getContentText()); } catch(e) { return { sucesso: false, erro: "Hub retornou formato inválido na validação de serviço." }; }
    
    if (!json.sucesso) return { sucesso: false, erro: json.erro || json.mensagem || "Acesso de serviço negado." };
    
    let clienteId = json.spreadsheet_id || json.dados.spreadsheet_id || json.dados.id_planilha_dados;
    if(!clienteId) return { sucesso: false, erro: "O Hub autenticou o serviço, mas não devolveu a spreadsheet_id."};
    
    const ss = obterBancoDados(clienteId);
    const sheetCad = ss.getSheetByName("01_Cadastros");
    if (!sheetCad) return { sucesso: false, erro: "Base de dados do cliente não formatada." };
    
    const dadosCad = sheetCad.getDataRange().getValues();
    for (let i = 1; i < dadosCad.length; i++) {
      if (String(dadosCad[i][6]).trim().toUpperCase() === String(tokenLocal).trim().toUpperCase() && String(dadosCad[i][4]).trim().toUpperCase() === "ATIVO") {
        let userDados = { nome: String(dadosCad[i][1]).trim(), login: tokenLocal, funcao: String(dadosCad[i][7] || "User").trim(), lojas: String(dadosCad[i][2]).trim(), gestor: String(dadosCad[i][3]).trim() };
        return { sucesso: true, token: tokenLocal, clienteId: clienteId, isTokenLocal: true, dados: userDados };
      }
    }
    return { sucesso: false, erro: "Token inválido ou colaborador inativo na base local." };
  } catch (e) { return { sucesso: false, erro: "Erro ao processar token: " + e.message }; }
}

function validarSessaoAtiva(token, clienteId, isTokenLocal) {
  if (!clienteId || !token) return { sucesso: false, erro: "Sessão corrompida. Faça login novamente." };
  
  if (!isTokenLocal) {
    const cachedUser = CacheService.getScriptCache().get(`SESS_${token}`);
    if (cachedUser) return { sucesso: true, dados: JSON.parse(cachedUser) };
    return { sucesso: false, erro: "Sessão do Hub expirada." };
  } else {
    const ss = obterBancoDados(clienteId);
    const sheetCad = ss.getSheetByName("01_Cadastros");
    const dadosCad = sheetCad.getDataRange().getValues();
    for (let i = 1; i < dadosCad.length; i++) {
      if (String(dadosCad[i][6]).trim().toUpperCase() === String(token).trim().toUpperCase() && String(dadosCad[i][4]).trim().toUpperCase() === "ATIVO") {
        return { sucesso: true, dados: { nome: String(dadosCad[i][1]).trim(), login: token, funcao: String(dadosCad[i][7] || "User").trim(), gestor: String(dadosCad[i][3]).trim() } };
      }
    }
    return { sucesso: false, erro: "Token local revogado." };
  }
}

function executarComLock(funcaoEscrita) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); return funcaoEscrita(); } 
  catch (e) { return { sucesso: false, erro: "Falha na Gravação: " + e.message }; } 
  finally { if(lock.hasLock()) lock.releaseLock(); }
}

function doGet(e) { return HtmlService.createHtmlOutputFromFile('index_iFeedback').setTitle('iFeedback Corporate v3.0').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); }

// ==========================================
// 5. FUNÇÕES AUXILIARES
// ==========================================
function _n(val) {
  if(typeof val === 'number') return val;
  let str = String(val).trim(); if (!str) return 0;
  if (str.includes(',')) str = str.replace(/\./g, '').replace(',', '.'); else { let parts = str.split('.'); if (parts.length > 1 && parts[parts.length - 1].length === 3) str = str.replace(/\./g, ''); }
  return parseFloat(str) || 0;
}

function _parseDataSegura(val) {
  if (!val) return new Date(); if (val instanceof Date) return val;
  let str = String(val).trim();
  if (str.includes('/')) { let p = str.split('/'); return new Date(p[2], p[1]-1, p[0]); } 
  else if (str.includes('-')) { let p = str.split('-'); return new Date(p[0], p[1]-1, p[2]); }
  return new Date(str);
}

function getFechasPeriodo(pStr) {
  if(!pStr) return null;
  let str = String(pStr).trim().toUpperCase(); let start, end;
  try {
      if (str.includes(':')) { let p = str.split(':'); let d1 = p[0]; let d2 = p[1]; start = new Date(d1.substring(0,4), parseInt(d1.substring(4,6))-1, d1.substring(6,8)); end = new Date(d2.substring(0,4), parseInt(d2.substring(4,6))-1, d2.substring(6,8), 23, 59, 59);
      } else if (str.includes('-Q')) { let p = str.split('-Q'); let ano = parseInt(p[0]); let q = parseInt(p[1]); start = new Date(ano, (q-1)*3, 1); end = new Date(ano, (q-1)*3 + 3, 0); 
      } else if (str.includes('-S')) { let p = str.split('-S'); let ano = parseInt(p[0]); let s = parseInt(p[1]); start = new Date(ano, (s-1)*6, 1); end = new Date(ano, (s-1)*6 + 6, 0);
      } else if (str.includes('-A')) { let ano = parseInt(str.split('-A')[0]); start = new Date(ano, 0, 1); end = new Date(ano, 11, 31);
      } else if (str.includes('-')) { let p = str.split('-'); let ano = parseInt(p[0]); let m = parseInt(p[1]) - 1; start = new Date(ano, m, 1); end = new Date(ano, m + 1, 0);
      } else { let ano = new Date().getFullYear(); start = new Date(ano, 0, 1); end = new Date(ano, 11, 31); }
      return { start: start.getTime(), end: end.getTime(), dateStart: start, dateEnd: end, originalStr: pStr };
  } catch(e) { return null; }
}

function _getEquipeHierarquia(nomeRaiz, dadosCad) {
  let equipe = new Set(); let fila = [nomeRaiz.trim().toUpperCase()];
  while (fila.length > 0) {
    let atual = fila.shift();
    for (let i = 1; i < dadosCad.length; i++) {
       let gestor = String(dadosCad[i][3]).trim().toUpperCase(); let nome = String(dadosCad[i][1]).trim().toUpperCase();
       if (gestor === atual && !equipe.has(nome)) { equipe.add(nome); fila.push(nome); }
    }
  }
  return Array.from(equipe);
}

function _getMetaScore(alvoMeta, nomeVisao, isEquipe, gestorColab, lojasColabArray) {
    let alvo = alvoMeta.trim().toUpperCase();
    if (alvo === 'REDE' || alvo === 'TODOS' || alvo === 'LOJAS TOTAL') return 1;
    if (isEquipe) { if (alvo === nomeVisao) return 3; return 0; } 
    else { let isLoja = lojasColabArray.some(l => { let lv = l.trim().toUpperCase(); return alvo === lv || alvo === ('LOJA ' + lv); }); if (isLoja) return 2; if (gestorColab && alvo === 'EQUIPE ' + gestorColab) return 2; if (alvo === nomeVisao || alvo.split(',').map(s=>s.trim()).includes(nomeVisao)) return 3; }
    return 0;
}

function _getBestTargetForUser(nome, ind, dadosMetas, cadastros) {
    let gestor = ""; let lojasArr = [];
    for (let i = 1; i < cadastros.length; i++) {
        if (String(cadastros[i][1]).trim().toUpperCase() === nome) { gestor = String(cadastros[i][3]||"").trim().toUpperCase(); let l = String(cadastros[i][2]||"").trim().toUpperCase(); lojasArr = l === 'TODAS' ? ['TODAS'] : l.split(',').map(s=>s.trim()); break; }
    }
    let bestScore = 0; let bestVal = null; let bestPeriod = "";
    for (let i = dadosMetas.length - 1; i > 0; i--) {
        if (String(dadosMetas[i][3]).trim().toUpperCase() !== ind) continue;
        let alvo = String(dadosMetas[i][2]).trim().toUpperCase(); let score = _getMetaScore(alvo, nome, false, gestor, lojasArr); 
        if (score > bestScore) { bestScore = score; bestVal = _n(dadosMetas[i][4]); bestPeriod = dadosMetas[i][5]; }
    }
    return { val: bestVal, period: bestPeriod, score: bestScore };
}

// ==========================================
// 6. REGRAS DE NEGÓCIO E CRUD
// ==========================================
function carregarDadosBase(p, usuarioIdentidade) {
  try {
    const ss = obterBancoDados(p.clienteId);
    const dadosCad = ss.getSheetByName("01_Cadastros").getDataRange().getValues();
    
    let currentNome = usuarioIdentidade.nome; let currentFuncao = usuarioIdentidade.funcao;
    let optionsArray = []; let purasEntidades = new Set(); let alvosMetas = new Set();
    
    for (let i = 1; i < dadosCad.length; i++) {
      if (String(dadosCad[i][4]).trim() === "Ativo") {
        let nomeUsu = String(dadosCad[i][1]).trim();
        let funcaoUsu = String(dadosCad[i][7] || "User").trim(); 
        let gestorUsu = String(dadosCad[i][3] || "").trim(); let lojasUsu = String(dadosCad[i][2] || "").trim();
        
        alvosMetas.add(nomeUsu);
        if(funcaoUsu === "Gestor" || funcaoUsu === "Admin" || funcaoUsu === "Diretor") alvosMetas.add("Equipe " + nomeUsu);
        if(lojasUsu && lojasUsu !== "TODAS") lojasUsu.split(',').forEach(l => alvosMetas.add("Loja " + l.trim()));
        
        if (funcaoUsu.toUpperCase() === "OWNER") continue; 
        
        if (currentFuncao === "Admin" || currentFuncao === "Diretor" || currentFuncao === "Owner") { purasEntidades.add(nomeUsu); } 
        else if (currentFuncao === "Gestor") { if (nomeUsu === currentNome || gestorUsu === currentNome) purasEntidades.add(nomeUsu); } 
        else if (currentFuncao === "Colaborador" || currentFuncao === "Vendedor" || currentFuncao === "User") { if (nomeUsu === currentNome) purasEntidades.add(nomeUsu); }
      }
    }
    
    let arrayEntidadesPuras = Array.from(purasEntidades).sort();
    if (currentFuncao === "Admin" || currentFuncao === "Diretor" || currentFuncao === "Owner") {
        for(let nome of arrayEntidadesPuras) {
            let func = "User";
            for(let i=1; i<dadosCad.length; i++) { if(String(dadosCad[i][1]).trim() === nome) func = String(dadosCad[i][7]||"User").trim(); }
            if (func === "Gestor" || func === "Admin" || func === "Diretor") { optionsArray.push({ val: "EQUIPE " + nome, label: `👥 Equipe ${nome} (Consolidado)` }); optionsArray.push({ val: nome, label: `👤 ${nome} (Individual)` }); } 
            else { optionsArray.push({ val: nome, label: `👤 ${nome}` }); }
        }
    } else if (currentFuncao === "Gestor") {
        for(let nome of arrayEntidadesPuras) {
            if (nome === currentNome) { optionsArray.push({ val: "EQUIPE " + nome, label: `👥 Minha Equipe (Consolidado)` }); optionsArray.push({ val: nome, label: `👤 Meu Painel Individual` }); } 
            else { optionsArray.push({ val: nome, label: `👤 ${nome}` }); }
        }
    } else { optionsArray.push({ val: currentNome, label: `👤 ${currentNome}` }); }

    const dadosCat = ss.getSheetByName("01A_Catalogo_Metas").getDataRange().getValues(); let catalogo = [];
    for (let i = 1; i < dadosCat.length; i++) if (String(dadosCat[i][4]).trim() === "Ativo") catalogo.push({ indicador: dadosCat[i][1], tipo: dadosCat[i][2], calculo: dadosCat[i][3] });
    
    return { sucesso: true, entidadesOpts: optionsArray, entidades: arrayEntidadesPuras, alvos: Array.from(alvosMetas).sort(), catalogo: catalogo };
  } catch(e) { return { sucesso: false, erro: e.toString() }; }
}

function salvarMeta(p) {
  try { obterBancoDados(p.clienteId).getSheetByName("01B_Metas_Alvo").appendRow(["MT-"+new Date().getTime(), new Date(), p.alvoMeta, p.indicador, _n(p.valorAlvo), p.referenciaPeriodo, "Criado por " + p.usuarioLogado]); SpreadsheetApp.flush(); return { sucesso: true, msg: "Meta gravada com sucesso." }; } catch(e) { return { sucesso: false, erro: e.message }; }
}

function listarMetasAtivas(p) {
  try {
    const ss = obterBancoDados(p.clienteId); const dados = ss.getSheetByName("01B_Metas_Alvo").getDataRange().getValues(); const cadastros = ss.getSheetByName("01_Cadastros").getDataRange().getValues();
    let lista = []; let a_buscado = p.alvoBuscado ? String(p.alvoBuscado).trim().toUpperCase() : ""; let gestorBuscado = ""; let lojasArray = []; let isEquipe = a_buscado.startsWith("EQUIPE "); let membrosEquipe = [];
    if (isEquipe) { let nomeGestor = a_buscado.replace("EQUIPE ", ""); for (let i = 1; i < cadastros.length; i++) { if(String(cadastros[i][4]).trim() !== "Ativo") continue; if (String(cadastros[i][3]||"").trim().toUpperCase() === nomeGestor) membrosEquipe.push(String(cadastros[i][1]).trim().toUpperCase()); }
    } else if (a_buscado) { for (let i = 1; i < cadastros.length; i++) { if (String(cadastros[i][1]).trim().toUpperCase() === a_buscado) { gestorBuscado = String(cadastros[i][3] || "").trim().toUpperCase(); let l = String(cadastros[i][2]).trim().toUpperCase(); lojasArray = l === 'TODAS' ? ['TODAS'] : l.split(',').map(s=>s.trim()); break; } } }

    for (let i = 1; i < dados.length; i++) {
      let alvoLinha = String(dados[i][2]).trim().toUpperCase(); let exibeLinha = false;
      if (a_buscado) { if(isEquipe) { if (alvoLinha === 'REDE' || alvoLinha === 'TODOS' || alvoLinha === 'LOJAS TOTAL' || alvoLinha === a_buscado) exibeLinha = true; membrosEquipe.forEach(m => { if (alvoLinha === m || alvoLinha.split(',').map(s=>s.trim()).includes(m)) exibeLinha = true; }); } else { exibeLinha = _getMetaScore(alvoLinha, a_buscado, isEquipe, gestorBuscado, lojasArray) > 0; } } else { exibeLinha = true; }
      if (exibeLinha) { let dF = ""; try { dF = Utilities.formatDate(_parseDataSegura(dados[i][1]), Session.getScriptTimeZone(), "dd/MM/yy"); } catch(e) { dF = "-"; } lista.push({ id: dados[i][0], data: dF, alvo: dados[i][2], indicador: dados[i][3], valor: dados[i][4], periodo: dados[i][5] }); }
    }
    return { sucesso: true, metas: lista.reverse() };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function editarMeta(p) {
  try {
    const aba = obterBancoDados(p.clienteId).getSheetByName("01B_Metas_Alvo"); const dados = aba.getDataRange().getValues(); let dataAuditoria = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    for (let i = 1; i < dados.length; i++) { if (dados[i][0] === p.idMeta) { aba.getRange(i + 1, 3, 1, 4).setValues([[p.alvoMeta, p.indicador, _n(p.valorAlvo), p.referenciaPeriodo]]); aba.getRange(i + 1, 7).setValue("Editado por " + p.usuarioLogado + " em " + dataAuditoria); SpreadsheetApp.flush(); return { sucesso: true, msg: "Meta atualizada." }; } }
    return { sucesso: false, erro: "ID não encontrado." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function salvarResultadoDiario(p) {
  try { obterBancoDados(p.clienteId).getSheetByName("03_Resultados_Diarios").appendRow(["RS-"+new Date().getTime(), p.data, p.colaborador, p.indicador, _n(p.valor)]); SpreadsheetApp.flush(); return { sucesso: true, msg: "Resultado apurado na base." }; } catch(e) { return { sucesso: false, erro: e.message }; }
}

function listarResultados(p) {
  try {
    const dados = obterBancoDados(p.clienteId).getSheetByName("03_Resultados_Diarios").getDataRange().getValues(); let lista = []; let c_buscado = p.colaborador ? String(p.colaborador).trim().toUpperCase() : "";
    for (let i = 1; i < dados.length; i++) { let c_linha = String(dados[i][2]).trim().toUpperCase(); if (!c_buscado || c_linha === c_buscado) { let dF = ""; try { dF = Utilities.formatDate(_parseDataSegura(dados[i][1]), Session.getScriptTimeZone(), "dd/MM/yyyy"); } catch(e) { dF = "-"; } lista.push({ id: dados[i][0], data: dF, dataRaw: dados[i][1], colaborador: dados[i][2], indicador: dados[i][3], valor: dados[i][4] }); } }
    return { sucesso: true, resultados: lista.reverse().slice(0, 100) };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function editarResultado(p) {
  try {
    const aba = obterBancoDados(p.clienteId).getSheetByName("03_Resultados_Diarios"); const dados = aba.getDataRange().getValues();
    for (let i = 1; i < dados.length; i++) { if (dados[i][0] === p.idResultado) { aba.getRange(i + 1, 2).setValue(p.data); aba.getRange(i + 1, 3).setValue(p.colaborador); aba.getRange(i + 1, 4).setValue(p.indicador); aba.getRange(i + 1, 5).setValue(_n(p.valor)); SpreadsheetApp.flush(); return { sucesso: true, msg: "Lançamento atualizado." }; } }
    return { sucesso: false, erro: "Lançamento não encontrado." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function salvarMarco(p) {
  try { obterBancoDados(p.clienteId).getSheetByName("02_Sessoes_Feedback").appendRow([ "FB-"+new Date().getTime(), p.dataSessao, p.colaborador, p.gestor, p.indicador, _n(p.perfAtual), _n(p.desempenhoDesejado), p.diagnostico, p.acao, p.prazo, "Aberto", "", "Criado por " + p.usuarioLogado ]); SpreadsheetApp.flush(); return { sucesso: true, msg: "Ciclo de Mentoria iniciado." }; } catch(e) { return { sucesso: false, erro: e.message }; }
}

function editarMarco(p) {
  try {
    const aba = obterBancoDados(p.clienteId).getSheetByName("02_Sessoes_Feedback"); const dados = aba.getDataRange().getValues(); let dataAuditoria = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0] === p.idMarco) { aba.getRange(i + 1, 2).setValue(p.dataSessao); aba.getRange(i + 1, 3).setValue(p.colaborador); aba.getRange(i + 1, 5).setValue(p.indicador); aba.getRange(i + 1, 6).setValue(_n(p.perfAtual)); aba.getRange(i + 1, 7).setValue(_n(p.desempenhoDesejado)); aba.getRange(i + 1, 8).setValue(p.diagnostico); aba.getRange(i + 1, 9).setValue(p.acao); aba.getRange(i + 1, 10).setValue(p.prazo); aba.getRange(i + 1, 13).setValue("Editado por " + p.usuarioLogado + " em " + dataAuditoria); SpreadsheetApp.flush(); return { sucesso: true, msg: "Marco atualizado." }; }
    }
    return { sucesso: false, erro: "Marco não encontrado." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function adicionarEvolucaoMarco(p) {
  try {
    const aba = obterBancoDados(p.clienteId).getSheetByName("02_Sessoes_Feedback"); const dados = aba.getDataRange().getValues(); let dataFormatada = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM HH:mm");
    for (let i = 1; i < dados.length; i++) { if (dados[i][0] === p.idMarco) { let oldLog = String(dados[i][11] || ""); let newLog = `[${dataFormatada}] ${p.usuarioLogado}: ${p.textoLog}\n${oldLog}`; aba.getRange(i + 1, 12).setValue(newLog); SpreadsheetApp.flush(); return { sucesso: true, msg: "Evolução registrada." }; } }
    return { sucesso: false, erro: "Marco não encontrado." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function encerrarMarco(p) {
  try {
    const aba = obterBancoDados(p.clienteId).getSheetByName("02_Sessoes_Feedback"); const dados = aba.getDataRange().getValues(); let dataAuditoria = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    for (let i = 1; i < dados.length; i++) { if (dados[i][0] === p.idMarco) { aba.getRange(i + 1, 11).setValue("Concluído"); aba.getRange(i + 1, 13).setValue("Encerrado por " + p.usuarioLogado + " em " + dataAuditoria); SpreadsheetApp.flush(); return { sucesso: true, msg: "Ciclo de Feedback encerrado." }; } }
    return { sucesso: false, erro: "Marco não encontrado." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function listarMarcos(p) {
  try {
    const ss = obterBancoDados(p.clienteId); const dados = ss.getSheetByName("02_Sessoes_Feedback").getDataRange().getValues(); const cadastros = ss.getSheetByName("01_Cadastros").getDataRange().getValues();
    let lista = []; let c_buscado = p.colaborador ? String(p.colaborador).trim().toUpperCase() : ""; let isEquipe = c_buscado.startsWith("EQUIPE "); let nomeGestor = isEquipe ? c_buscado.replace("EQUIPE ", "") : c_buscado; let membrosEquipe = [];
    if (isEquipe) { for (let i = 1; i < cadastros.length; i++) { if(String(cadastros[i][4]).trim() !== "Ativo") continue; if (String(cadastros[i][3]||"").trim().toUpperCase() === nomeGestor) membrosEquipe.push(String(cadastros[i][1]).trim().toUpperCase()); } }

    for (let i = 1; i < dados.length; i++) {
      let c_linha = String(dados[i][2]).trim().toUpperCase(); let exibeLinha = false;
      if (c_buscado) { if (isEquipe) { if (membrosEquipe.includes(c_linha)) exibeLinha = true; } else { if (c_linha === c_buscado) exibeLinha = true; } } else { exibeLinha = true; }
      
      if (exibeLinha) {
        let dF = ""; try { dF = Utilities.formatDate(_parseDataSegura(dados[i][1]), Session.getScriptTimeZone(), "dd/MM/yyyy"); } catch(e) { dF = "-"; }
        let pF = ""; try { pF = Utilities.formatDate(_parseDataSegura(dados[i][9]), Session.getScriptTimeZone(), "dd/MM/yyyy"); } catch(e) { pF = "-"; }
        let perfAtual = dados[i][5] || 0; let desempDesejado = dados[i][6] || 0; let diagnostico = dados[i][7] || "";
        lista.push({ id: dados[i][0], data: dF, dataRaw: dados[i][1], colaborador: dados[i][2], gestor: dados[i][3], indicador: dados[i][4], perfAtual: perfAtual, desempenhoDesejado: desempDesejado, diagnostico: diagnostico, acao: dados[i][8], prazo: pF, prazoRaw: dados[i][9], status: dados[i][10], log: dados[i][11] });
      }
    }
    return { sucesso: true, marcos: lista.reverse() };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function adicionarTarefa(p) {
  try {
    if (!p.clienteId) return { sucesso: false, erro: "Erro de sessão: ID da Planilha ausente." };
    const ss = obterBancoDados(p.clienteId);
    const aba = ss.getSheetByName("04_Tarefas_Acao"); 
    if(!aba) return { sucesso: false, erro: "Aba '04_Tarefas_Acao' não encontrada na planilha do cliente."};
    
    let idMarco = p.idMarco || p.idSessao || "";
    if (!idMarco) return { sucesso: false, erro: "ID do Marco de Feedback não fornecido."};

    // Insere a tarefa
    aba.appendRow(["TRF-"+new Date().getTime(), idMarco, p.descricao, p.responsavel, p.prazo, "Pendente", ""]);
    
    // Força a gravação imediata na nuvem
    SpreadsheetApp.flush(); 
    
    return { sucesso: true, msg: "Tarefa adicionada à esteira." };
  } catch(e) { return { sucesso: false, erro: "Erro na gravação: " + e.message }; }
}

function mudarStatusTarefa(p) {
  try {
    const aba = obterBancoDados(p.clienteId).getSheetByName("04_Tarefas_Acao"); if(!aba) return { sucesso: false, erro: "Aba de tarefas não encontrada."};
    const dados = aba.getDataRange().getValues(); let dataFormatada = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy");
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0] === p.idTarefa) {
        aba.getRange(i + 1, 6).setValue(p.novoStatus || p.status);
        if (p.novoStatus === "Concluído" || p.status === "Concluído") aba.getRange(i + 1, 7).setValue(dataFormatada); else aba.getRange(i + 1, 7).setValue("");
        SpreadsheetApp.flush();
        return { sucesso: true, msg: "Status da tarefa atualizado." };
      }
    }
    return { sucesso: false, erro: "Tarefa não encontrada." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function listarAcompanhamento(p) {
  try {
    const ss = obterBancoDados(p.clienteId);
    const sheetMarcos = ss.getSheetByName("02_Sessoes_Feedback"); const sheetTarefas = ss.getSheetByName("04_Tarefas_Acao"); const sheetCadastros = ss.getSheetByName("01_Cadastros");
    if (!sheetMarcos || !sheetCadastros) return { sucesso: true, acompanhamentos: [] };

    const dadosMarcos = sheetMarcos.getDataRange().getValues(); const dadosTarefas = sheetTarefas ? sheetTarefas.getDataRange().getValues() : []; const cadastros = sheetCadastros.getDataRange().getValues();
    
    let c_buscado = p.colaborador ? String(p.colaborador).trim().toUpperCase() : ""; let isEquipe = c_buscado.startsWith("EQUIPE "); let nomeGestor = isEquipe ? c_buscado.replace("EQUIPE ", "") : c_buscado; let membrosEquipe = [];
    if (isEquipe) { for (let i = 1; i < cadastros.length; i++) { if(String(cadastros[i][4]).trim() !== "Ativo") continue; if (String(cadastros[i][3]||"").trim().toUpperCase() === nomeGestor) membrosEquipe.push(String(cadastros[i][1]).trim().toUpperCase()); } }

    let marcosMap = {}; let listaMarcos = [];
    for (let i = 1; i < dadosMarcos.length; i++) {
      let c_linha = String(dadosMarcos[i][2]).trim().toUpperCase(); let exibeLinha = false;
      if (c_buscado) { if (isEquipe) { if (membrosEquipe.includes(c_linha)) exibeLinha = true; } else { if (c_linha === c_buscado) exibeLinha = true; } } else { exibeLinha = true; }
      
      if (exibeLinha) {
        let idMarco = dadosMarcos[i][0];
        let dF = ""; try { dF = Utilities.formatDate(_parseDataSegura(dadosMarcos[i][1]), Session.getScriptTimeZone(), "dd/MM/yyyy"); } catch(e) { dF = "-"; }
        let pF = ""; try { pF = Utilities.formatDate(_parseDataSegura(dadosMarcos[i][9]), Session.getScriptTimeZone(), "dd/MM/yyyy"); } catch(e) { pF = "-"; }
        let objMarco = { id: idMarco, data: dF, colaborador: dadosMarcos[i][2], criadorSessao: dadosMarcos[i][3], indicador: dadosMarcos[i][4], acao_macro: dadosMarcos[i][8], prazo: pF, status: dadosMarcos[i][10], tarefas: [], perfAtual: dadosMarcos[i][5], desempDesejado: dadosMarcos[i][6], diagnostico: dadosMarcos[i][7], prazoRaw: dadosMarcos[i][9], log: dadosMarcos[i][11] };
        marcosMap[idMarco] = objMarco; listaMarcos.push(objMarco);
      }
    }

    for (let i = 1; i < dadosTarefas.length; i++) {
      let idMarcoRef = dadosTarefas[i][1];
      if (marcosMap[idMarcoRef]) {
        let pF = ""; try { pF = Utilities.formatDate(_parseDataSegura(dadosTarefas[i][4]), Session.getScriptTimeZone(), "dd/MM/yyyy"); } catch(e) { pF = "-"; }
        marcosMap[idMarcoRef].tarefas.push({ idTarefa: dadosTarefas[i][0], desc: dadosTarefas[i][2], resp: dadosTarefas[i][3], prazo: pF, status: dadosTarefas[i][5] });
      }
    }
    
    let finalLista = listaMarcos.map(f => {
       let total = f.tarefas.length; let concluidas = f.tarefas.filter(t => t.status === "Concluído").length;
       f.execucao = total === 0 ? (f.status === 'Concluído' ? 100 : 0) : Math.round((concluidas / total) * 100);
       return f;
    });

    return { sucesso: true, acompanhamentos: finalLista.reverse() };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function getMotorEvolucao(p) {
  try {
    const ss = obterBancoDados(p.clienteId); const v_buscado = String(p.colaborador || p.vendedor || "").trim().toUpperCase(); const i_buscado = String(p.indicador).trim().toUpperCase(); const isAcumulado = p.tipoCalculo === 'Acumulado' || p.tipoCalculo === 'ACUMULADO';
    let isEquipe = v_buscado.startsWith("EQUIPE "); let nomeGestorEquipe = isEquipe ? v_buscado.replace("EQUIPE ", "") : "";
    
    let membrosAnalise = []; const cadastros = ss.getSheetByName("01_Cadastros").getDataRange().getValues();
    for (let i = 1; i < cadastros.length; i++) {
        if(String(cadastros[i][4]).trim() !== "Ativo") continue;
        let nomeUpper = String(cadastros[i][1]).trim().toUpperCase(); let gestorDireto = String(cadastros[i][3] || "").trim().toUpperCase();
        if (isEquipe) { if (gestorDireto === nomeGestorEquipe) membrosAnalise.push(nomeUpper); } else { if (nomeUpper === v_buscado) membrosAnalise.push(nomeUpper); }
    }

    const dadosMetas = ss.getSheetByName("01B_Metas_Alvo").getDataRange().getValues(); const dadosResultados = ss.getSheetByName("03_Resultados_Diarios").getDataRange().getValues();
    let allResults = [];
    for(let i=1; i<dadosResultados.length; i++) { let dObj = _parseDataSegura(dadosResultados[i][1]); if (!isNaN(dObj.getTime())) allResults.push({ raw: dObj.getTime(), vend: String(dadosResultados[i][2]).trim().toUpperCase(), ind: String(dadosResultados[i][3]).trim().toUpperCase(), val: _n(dadosResultados[i][4]) }); }
    
    let sumTargetsAcc = 0; let sumTargetsAvg = 0; let countTargetsAvg = 0; let perObjConsolidado = null; let hasAtLeastOneResult = false;
    membrosAnalise.forEach(m => {
        let metaObj = _getBestTargetForUser(m, i_buscado, dadosMetas, cadastros);
        if (metaObj.score > 0) {
            let pObj = getFechasPeriodo(metaObj.period ? metaObj.period : (new Date().getFullYear() + "-" + String(new Date().getMonth()+1).padStart(2,'0')));
            if(!perObjConsolidado) perObjConsolidado = pObj; 
            let m_lancsCount = 0;
            if (pObj) { allResults.forEach(r => { if (r.ind === i_buscado && r.vend === m && r.raw >= pObj.start && r.raw <= pObj.end) m_lancsCount++; }); }
            if (isAcumulado) { sumTargetsAcc += metaObj.val; if(m_lancsCount > 0) hasAtLeastOneResult = true; } else { if (m_lancsCount > 0) { sumTargetsAvg += metaObj.val; countTargetsAvg++; hasAtLeastOneResult = true; } }
        }
    });
    
    if (!hasAtLeastOneResult) return { sucesso: false, erro: "Sem apurações." };
    if (!perObjConsolidado) return { sucesso: false, erro: "Período indefinido." };
    
    let metaAlvo = isAcumulado ? sumTargetsAcc : (countTargetsAvg > 0 ? sumTargetsAvg / countTargetsAvg : 0);
    let mapDatas = new Map(); let somaGlobalPorData = {}; let contagemGlobalPorData = {};
    
    allResults.forEach(r => {
        if (r.ind === i_buscado && r.raw >= perObjConsolidado.start && r.raw <= perObjConsolidado.end) {
            let dataObjDate = new Date(r.raw); let dStr = Utilities.formatDate(dataObjDate, Session.getScriptTimeZone(), "dd/MM"); 
            if(!somaGlobalPorData[dStr]) { somaGlobalPorData[dStr] = 0; contagemGlobalPorData[dStr] = 0; }
            somaGlobalPorData[dStr] += r.val; contagemGlobalPorData[dStr] += 1;
            if (membrosAnalise.includes(r.vend)) { 
                if(!mapDatas.has(r.raw)) mapDatas.set(r.raw, { raw: dataObjDate, resColabs: new Map(), marco: [] }); 
                let diaMap = mapDatas.get(r.raw).resColabs;
                if(!diaMap.has(r.vend)) diaMap.set(r.vend, {sum: 0, count: 0});
                diaMap.get(r.vend).sum += r.val; diaMap.get(r.vend).count++;
            }
        }
    });
    
    const dadosFeedback = ss.getSheetByName("02_Sessoes_Feedback").getDataRange().getValues();
    for (let i = 1; i < dadosFeedback.length; i++) {
      let f = dadosFeedback[i]; let colabSessao = String(f[2]).trim().toUpperCase();
      if (membrosAnalise.includes(colabSessao) && String(f[4]).trim().toUpperCase() === i_buscado) {
        let dataObj = _parseDataSegura(f[1]);
        if (dataObj.getTime() >= perObjConsolidado.start && dataObj.getTime() <= perObjConsolidado.end) {
            if(!mapDatas.has(dataObj.getTime())) mapDatas.set(dataObj.getTime(), { raw: dataObj, resColabs: new Map(), marco: [] });
            mapDatas.get(dataObj.getTime()).marco.push({ diag: f[7], acao: f[8], colab: colabSessao });
        }
      }
    }

    let arrDatas = Array.from(mapDatas.values()).sort((a, b) => a.raw - b.raw);
    let labelsData = []; let curvaRealizado = []; let curvaMeta = []; let curvaMedia = []; let marcosFeedback = [];
    let acumulador = 0; let acumuladorMedia = 0; let ultimoReal = 0; let ultimaMedia = 0; let marcoContador = 1;
    
    arrDatas.forEach(dia => {
        let dStr = Utilities.formatDate(dia.raw, Session.getScriptTimeZone(), "dd/MM"); labelsData.push(dStr);
        let realDiaTotal = 0; let countAverages = 0;
        if (isAcumulado) { dia.resColabs.forEach(stats => realDiaTotal += stats.sum); } else { dia.resColabs.forEach(stats => { realDiaTotal += (stats.sum / stats.count); countAverages++; }); }

        if(dia.resColabs.size > 0) {
            let mediaGlobalDia = somaGlobalPorData[dStr] / (contagemGlobalPorData[dStr] || 1);
            if(isAcumulado) { acumulador += realDiaTotal; acumuladorMedia += mediaGlobalDia; ultimoReal = acumulador; ultimaMedia = acumuladorMedia; } else { ultimoReal = countAverages > 0 ? (realDiaTotal / countAverages) : 0; ultimaMedia = mediaGlobalDia; }
        }
        curvaRealizado.push(ultimoReal); curvaMedia.push(ultimaMedia); curvaMeta.push(metaAlvo);
        if(dia.marco.length > 0) { dia.marco.forEach(m => { marcosFeedback.push({ x: dStr, y: ultimoReal, diagnostico: m.diag, acao: m.acao, labelMarco: `Ação ${marcoContador} (${m.colab})` }); marcoContador++; }); }
    });

    let curvaProjecao = new Array(labelsData.length).fill(null);
    if (isAcumulado && arrDatas.length > 0) {
        let lastDateObj = arrDatas[arrDatas.length-1].raw; let diaAtual = Math.floor((lastDateObj.getTime() - perObjConsolidado.start) / (1000*60*60*24)) + 1;
        let dTotal = Math.floor((perObjConsolidado.end - perObjConsolidado.start) / (1000*60*60*24)) + 1;
        if(diaAtual > dTotal) diaAtual = dTotal; let projecaoValor = (ultimoReal / diaAtual) * dTotal;
        let dStrEnd = Utilities.formatDate(perObjConsolidado.dateEnd, Session.getScriptTimeZone(), "dd/MM");
        curvaProjecao[curvaProjecao.length - 1] = ultimoReal; 
        if (labelsData[labelsData.length - 1] !== dStrEnd) { labelsData.push(dStrEnd); curvaRealizado.push(null); curvaMedia.push(null); curvaMeta.push(metaAlvo); curvaProjecao.push(projecaoValor); } else { curvaProjecao[curvaProjecao.length - 1] = projecaoValor; }
    }
    
    return { sucesso: true, meta: metaAlvo, labels: labelsData, resultados: curvaRealizado, curvaMedia: curvaMedia, curvaProjecao: curvaProjecao, linhaMeta: curvaMeta, marcos: marcosFeedback };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function getResumoPerformanceVendedor(p) {
  try {
    const ss = obterBancoDados(p.clienteId); const v_buscado = String(p.colaborador || p.vendedor || "").trim().toUpperCase();
    const dadosCat = ss.getSheetByName("01A_Catalogo_Metas").getDataRange().getValues(); let mapaDicionario = {};
    for (let i = 1; i < dadosCat.length; i++) { if (String(dadosCat[i][4]).trim() === "Ativo") { mapaDicionario[String(dadosCat[i][1]).trim().toUpperCase()] = { tipo: dadosCat[i][2], calculo: dadosCat[i][3] }; } }
    
    const dadosResultados = ss.getSheetByName("03_Resultados_Diarios").getDataRange().getValues(); const cadastros = ss.getSheetByName("01_Cadastros").getDataRange().getValues(); const dadosMetas = ss.getSheetByName("01B_Metas_Alvo").getDataRange().getValues();
    let allResults = [];
    for(let i=1; i<dadosResultados.length; i++) { let dObj = _parseDataSegura(dadosResultados[i][1]); if (!isNaN(dObj.getTime())) allResults.push({ raw: dObj.getTime(), vend: String(dadosResultados[i][2]).trim().toUpperCase(), ind: String(dadosResultados[i][3]).trim().toUpperCase(), val: _n(dadosResultados[i][4]) }); }

    let isEquipe = v_buscado.startsWith("EQUIPE "); let nomeGestorEquipe = isEquipe ? v_buscado.replace("EQUIPE ", "") : ""; let membrosAnalise = []; let lideradosAtivos = [];
    for (let i = 1; i < cadastros.length; i++) {
        if(String(cadastros[i][4]).trim() !== "Ativo") continue;
        let nomeUpper = String(cadastros[i][1]).trim().toUpperCase(); let gestorDireto = String(cadastros[i][3] || "").trim().toUpperCase();
        if (isEquipe) { if (gestorDireto === nomeGestorEquipe) { membrosAnalise.push(nomeUpper); lideradosAtivos.push(nomeUpper); } } else { if (nomeUpper === v_buscado) membrosAnalise.push(nomeUpper); if (gestorDireto === v_buscado) lideradosAtivos.push(nomeUpper); }
    }

    let resumo = []; let drilldown = [];
    Object.keys(mapaDicionario).forEach(ind => {
        let info = mapaDicionario[ind]; let hasAtLeastOneResult = false; 
        let sumTargetsAcc = 0; let sumTargetsAvg = 0; let countTargetsAvg = 0; let sumResultsAcc = 0; let sumResultsAvg = 0; let countResultsAvg = 0;
        let maxDataLancamento = null; let perObjConsolidated = null; let resLideradosTemp = []; 
        
        membrosAnalise.forEach(m => {
            let metaObj = _getBestTargetForUser(m, ind, dadosMetas, cadastros); if (metaObj.score === 0) return; 
            let pObj = getFechasPeriodo(metaObj.period ? metaObj.period : (new Date().getFullYear() + "-" + String(new Date().getMonth()+1).padStart(2,'0')));
            if(!perObjConsolidated) perObjConsolidated = pObj; 
            let m_realTotal = 0; let m_lancsCount = 0;
            if(pObj) { allResults.forEach(r => { if (r.ind === ind && r.vend === m && r.raw >= pObj.start && r.raw <= pObj.end) { m_realTotal += r.val; m_lancsCount++; if (!maxDataLancamento || r.raw > maxDataLancamento) maxDataLancamento = r.raw; } }); }
            
            if (m_lancsCount > 0) hasAtLeastOneResult = true;
            let m_finalReal = (info.calculo === 'Acumulado') ? m_realTotal : (m_lancsCount > 0 ? m_realTotal / m_lancsCount : 0);
            let m_meta = metaObj.val || 0; let m_ating = m_meta === 0 ? 0 : Math.round((m_finalReal / m_meta) * 100);
            if (info.calculo === 'Acumulado') { sumTargetsAcc += m_meta; sumResultsAcc += m_finalReal; if (isEquipe || lideradosAtivos.length > 0) resLideradosTemp.push({ nome: m, kpi: { indicador: ind, realizado: m_finalReal, meta: m_meta, atingimento: m_ating, calculo: info.calculo } });
            } else { if (m_lancsCount > 0) { sumTargetsAvg += m_meta; countTargetsAvg++; sumResultsAvg += m_finalReal; countResultsAvg++; if (isEquipe || lideradosAtivos.length > 0) resLideradosTemp.push({ nome: m, kpi: { indicador: ind, realizado: m_finalReal, meta: m_meta, atingimento: m_ating, calculo: info.calculo } }); } }
        });
        if (!hasAtLeastOneResult) return; 
        
        let finalTarget = 0; let finalResult = 0;
        if (info.calculo === 'Acumulado') { finalTarget = sumTargetsAcc; finalResult = sumResultsAcc; } else { finalTarget = countTargetsAvg > 0 ? (sumTargetsAvg / countTargetsAvg) : 0; finalResult = countResultsAvg > 0 ? (sumResultsAvg / countResultsAvg) : 0; }
        let atingimento = finalTarget === 0 ? 0 : Math.round((finalResult / finalTarget) * 100);
        
        let g_realTotal = 0; let g_vendedoresSet = new Set(); let g_lancsCount = 0;
        allResults.forEach(r => { if (r.ind === ind && perObjConsolidated && r.raw >= perObjConsolidated.start && r.raw <= perObjConsolidated.end) { g_realTotal += r.val; g_vendedoresSet.add(r.vend); g_lancsCount++; } });
        let mediaGlobal = info.calculo === 'Acumulado' ? (g_realTotal / (g_vendedoresSet.size || 1)) : (g_lancsCount > 0 ? g_realTotal / g_lancsCount : 0);
        let compMedia = mediaGlobal === 0 ? 0 : Math.round((finalResult / mediaGlobal) * 100);
        
        let projecaoNum = 0;
        if (info.calculo === 'Acumulado' && maxDataLancamento && perObjConsolidated) {
            let dAtual = Math.floor((maxDataLancamento - perObjConsolidated.start) / (1000*60*60*24)) + 1; let dTotal = Math.floor((perObjConsolidated.end - perObjConsolidated.start) / (1000*60*60*24)) + 1;
            if(dAtual > dTotal) dAtual = dTotal; projecaoNum = (finalResult / dAtual) * dTotal;
        }
        resumo.push({ indicador: ind, meta: finalTarget, realizado: finalResult, atingimento: atingimento, compMedia: compMedia, projecao: projecaoNum, unidade: info.tipo === 'Monetário' ? 'R$' : (info.tipo === 'Percentual' ? '%' : ''), calculo: info.calculo, periodo: perObjConsolidated ? perObjConsolidated.originalStr : "" });
        if (isEquipe) { resLideradosTemp.forEach(rl => { let d = drilldown.find(x => x.nome === rl.nome); if (!d) { d = { nome: rl.nome, kpis: [] }; drilldown.push(d); } d.kpis.push(rl.kpi); }); }
    });

    if (!isEquipe && lideradosAtivos.length > 0) {
        lideradosAtivos.forEach(lid => {
            let resLid = [];
            Object.keys(mapaDicionario).forEach(ind => {
                let info = mapaDicionario[ind]; let metaObj = _getBestTargetForUser(lid, ind, dadosMetas, cadastros); if (metaObj.score === 0) return;
                let pObj = getFechasPeriodo(metaObj.period); let l_realTotal = 0; let l_lancsCount = 0;
                if (pObj) { allResults.forEach(r => { if(r.ind === ind && r.vend === lid && r.raw >= pObj.start && r.raw <= pObj.end) { l_realTotal += r.val; l_lancsCount++; } }); }
                if (l_lancsCount > 0 || info.calculo === 'Acumulado') {
                    let l_finalReal = (info.calculo === 'Acumulado') ? l_realTotal : (l_lancsCount > 0 ? l_realTotal / l_lancsCount : 0);
                    let l_ating = metaObj.val === 0 ? 0 : Math.round((l_finalReal / metaObj.val) * 100);
                    resLid.push({ indicador: ind, realizado: l_finalReal, meta: metaObj.val, atingimento: l_ating, calculo: info.calculo });
                }
            });
            if(resLid.length > 0) drilldown.push({ nome: lid, kpis: resLid });
        });
    }

    return { sucesso: true, resumo: resumo, drilldown: drilldown };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

// ==========================================
// 7. CRUD DE CADASTROS E TRAVA DE LICENÇA
// ==========================================
function listarCadastros(p, identidade) {
  try {
    const ss = obterBancoDados(p.clienteId);
    const dadosCad = ss.getSheetByName("01_Cadastros").getDataRange().getValues();
    
    let isAdminOrOwner = (identidade.funcao.toUpperCase() === "ADMIN" || identidade.funcao.toUpperCase() === "DIRETOR" || identidade.funcao.toUpperCase() === "OWNER");
    let equipePermitida = [];
    if (!isAdminOrOwner) { equipePermitida = _getEquipeHierarquia(identidade.nome, dadosCad); }
    
    let cadastros = [];
    for (let i = 1; i < dadosCad.length; i++) {
      let nome = String(dadosCad[i][1]).trim();
      if (!nome || nome.toUpperCase() === "OWNER") continue; 
      if (!isAdminOrOwner && nome.toUpperCase() !== identidade.nome.toUpperCase() && !equipePermitida.includes(nome.toUpperCase())) continue;

      let funcCad = String(dadosCad[i][7] || "User").trim(); 
      let loginOuToken = String(dadosCad[i][6] || "").trim(); 
      
      cadastros.push({ id: dadosCad[i][0], nome: nome, loja: dadosCad[i][2], gestor: dadosCad[i][3], status: dadosCad[i][4], sistema: dadosCad[i][5], login: loginOuToken, funcao: funcCad });
    }
    return { sucesso: true, cadastros: cadastros };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function salvarCadastro(dados, identidade) {
  try {
    const isAdminOrOwner = (identidade.funcao === "Admin" || identidade.funcao === "Diretor" || identidade.funcao === "Owner");
    if (!isAdminOrOwner && identidade.funcao !== "Gestor") return { sucesso: false, erro: "Sem permissão para cadastrar." };

    const ss = obterBancoDados(dados.clienteId);
    const sheetCad = ss.getSheetByName("01_Cadastros");
    const dadosCad = sheetCad.getDataRange().getValues();
    
    // VERIFICAÇÃO DE COTA (LICENCIAMENTO)
    const sheetConfigs = ss.getSheetByName("05_Configs");
    let limite = 9999;
    if (sheetConfigs) {
        let confs = sheetConfigs.getDataRange().getValues();
        for(let i=0; i<confs.length; i++) { if(confs[i][0] === "Limite_Usuarios") { limite = parseInt(confs[i][1]) || 9999; break; } }
    }
    let ativos = 0;
    for (let i=1; i<dadosCad.length; i++) { if(String(dadosCad[i][4]).trim().toUpperCase() === "ATIVO") ativos++; }
    if (ativos >= limite) return { sucesso: false, erro: `Limite do plano atingido (${ativos}/${limite} Colaboradores). Solicite upgrade no Hub.` };

    if (!isAdminOrOwner) {
      let equipePermitida = _getEquipeHierarquia(identidade.nome, dadosCad); equipePermitida.push(identidade.nome.toUpperCase());
      if (!equipePermitida.includes(String(dados.gestor).trim().toUpperCase())) { return { sucesso: false, erro: "Aloque colaboradores apenas na sua própria equipe." }; }
    }

    let tokenSalvar = dados.novoToken || Math.random().toString(36).substring(2, 7).toUpperCase();
    let maxId = 0;
    for (let i = 1; i < dadosCad.length; i++) { let id = parseInt(dadosCad[i][0]) || 0; if (id > maxId) maxId = id; }
    
    // Todos os cadastros locais agora são apenas Token (Sistema = NÃO)
    sheetCad.appendRow([maxId + 1, dados.nome, dados.loja, dados.gestor, "Ativo", "NÃO", tokenSalvar, dados.funcao]);
    SpreadsheetApp.flush();
    return { sucesso: true, msg: "Cadastro realizado com sucesso." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function editarCadastro(dados, identidade) {
  try {
    const isAdminOrOwner = (identidade.funcao === "Admin" || identidade.funcao === "Diretor" || identidade.funcao === "Owner");
    if (!isAdminOrOwner && identidade.funcao !== "Gestor") return { sucesso: false, erro: "Sem permissão para editar." };

    const ss = obterBancoDados(dados.clienteId);
    const sheetCad = ss.getSheetByName("01_Cadastros");
    const dadosCad = sheetCad.getDataRange().getValues(); let nomeAntigo = "";
    let equipePermitida = []; if (!isAdminOrOwner) { equipePermitida = _getEquipeHierarquia(identidade.nome, dadosCad); }

    for (let i = 1; i < dadosCad.length; i++) {
      if (String(dadosCad[i][0]) === String(dados.id)) {
        nomeAntigo = String(dadosCad[i][1]).trim();
        
        if (!isAdminOrOwner) {
           if (!equipePermitida.includes(nomeAntigo.toUpperCase())) return { sucesso: false, erro: "Sem permissão para alterar este usuário." };
           let equipeMaisEleMesmo = [...equipePermitida, identidade.nome.toUpperCase()];
           if (!equipeMaisEleMesmo.includes(String(dados.gestor).trim().toUpperCase())) return { sucesso: false, erro: "Gestor inválido. Selecione você ou um de seus liderados." };
        }
        
        sheetCad.getRange(i + 1, 2).setValue(dados.nome); sheetCad.getRange(i + 1, 3).setValue(dados.loja); 
        sheetCad.getRange(i + 1, 4).setValue(dados.gestor); sheetCad.getRange(i + 1, 8).setValue(dados.funcao); 

        let sistAtual = String(dadosCad[i][5]).trim();
        if (sistAtual === "NÃO" && dados.novoToken) { sheetCad.getRange(i + 1, 7).setValue(dados.novoToken); } 
        SpreadsheetApp.flush();
        break;
      }
    }
    return { sucesso: true, msg: "Cadastro atualizado com sucesso." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function mudarStatusCadastro(dados, identidade) {
  try {
    const isAdminOrOwner = (identidade.funcao === "Admin" || identidade.funcao === "Diretor" || identidade.funcao === "Owner");
    if (!isAdminOrOwner && identidade.funcao !== "Gestor") return { sucesso: false, erro: "Sem permissão." };

    const ss = obterBancoDados(dados.clienteId);
    const sheetCad = ss.getSheetByName("01_Cadastros");
    const dadosCad = sheetCad.getDataRange().getValues(); let nomeAlvo = "";
    let equipePermitida = []; if (!isAdminOrOwner) { equipePermitida = _getEquipeHierarquia(identidade.nome, dadosCad); }

    // VERIFICAÇÃO DE COTA AO REATIVAR USUÁRIO
    if (dados.status === "Ativo") {
        const sheetConfigs = ss.getSheetByName("05_Configs"); let limite = 9999;
        if (sheetConfigs) { let confs = sheetConfigs.getDataRange().getValues(); for(let i=0; i<confs.length; i++) { if(confs[i][0] === "Limite_Usuarios") { limite = parseInt(confs[i][1]) || 9999; break; } } }
        let ativos = 0; for (let i=1; i<dadosCad.length; i++) { if(String(dadosCad[i][4]).trim().toUpperCase() === "ATIVO") ativos++; }
        if (ativos >= limite) return { sucesso: false, erro: `Limite do plano atingido. Impossível reativar usuário.` };
    }

    for (let i = 1; i < dadosCad.length; i++) {
      if (String(dadosCad[i][0]) === String(dados.id)) {
        nomeAlvo = String(dadosCad[i][1]).trim();
        if (nomeAlvo.toUpperCase() === identidade.nome.toUpperCase()) return { sucesso: false, erro: "Você não pode mudar seu próprio status." };
        if (!isAdminOrOwner && !equipePermitida.includes(nomeAlvo.toUpperCase())) return { sucesso: false, erro: "Sem permissão para alterar este usuário." };
        sheetCad.getRange(i + 1, 5).setValue(dados.status); 
        SpreadsheetApp.flush();
        break;
      }
    }
    return { sucesso: true, msg: `Status atualizado para ${dados.status}.` };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function listarNomesUsuarios(p) {
  try {
    const ss = obterBancoDados(p.clienteId);
    const dadosCad = ss.getSheetByName("01_Cadastros").getDataRange().getValues();
    let nomes = [];
    for (let i = 1; i < dadosCad.length; i++) {
      if (String(dadosCad[i][4]).trim() === "Ativo") {
        let nome = String(dadosCad[i][1]).trim();
        if(nome.toUpperCase() === "OWNER") continue;
        let funcao = String(dadosCad[i][7] || "User").trim(); 
        let login = String(dadosCad[i][6] || "").trim();
        let sistema = String(dadosCad[i][5] || "NÃO").trim(); 
        nomes.push({ nome: nome, login: login, funcao: funcao, sistema: sistema });
      }
    }
    return { sucesso: true, nomes: nomes };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

// ==========================================
// 8. GESTÃO DO CATÁLOGO DE INDICADORES (ADMIN)
// ==========================================
function listarCatalogoAdmin(p) {
  try {
    const dados = obterBancoDados(p.clienteId).getSheetByName("01A_Catalogo_Metas").getDataRange().getValues();
    let lista = [];
    for (let i = 1; i < dados.length; i++) {
      if(!dados[i][0]) continue;
      lista.push({ id: dados[i][0], indicador: dados[i][1], tipo: dados[i][2], calculo: dados[i][3], status: dados[i][4] });
    }
    return { sucesso: true, catalogo: lista };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function salvarItemCatalogo(p, identidade) {
  try {
    if (identidade.funcao !== "Admin" && identidade.funcao !== "Owner" && identidade.funcao !== "Diretor") return { sucesso: false, erro: "Acesso negado. Apenas Administradores gerem o catálogo." };
    const aba = obterBancoDados(p.clienteId).getSheetByName("01A_Catalogo_Metas");
    const dados = aba.getDataRange().getValues();

    if (p.idEdicao) {
        for (let i = 1; i < dados.length; i++) {
            if (dados[i][0] === p.idEdicao) {
                aba.getRange(i + 1, 2).setValue(p.indicador); aba.getRange(i + 1, 3).setValue(p.tipo); aba.getRange(i + 1, 4).setValue(p.calculo);
                SpreadsheetApp.flush(); return { sucesso: true, msg: "Indicador atualizado no catálogo." };
            }
        }
        return { sucesso: false, erro: "Indicador não encontrado." };
    } else {
        // Valida se o nome já existe
        if (dados.some(r => String(r[1]).trim().toUpperCase() === String(p.indicador).trim().toUpperCase())) return { sucesso: false, erro: "Já existe um indicador com este nome." };
        
        let maxId = 0;
        for (let i = 1; i < dados.length; i++) {
            let idNum = parseInt(String(dados[i][0]).replace(/\D/g, ''));
            if (!isNaN(idNum) && idNum > maxId) maxId = idNum;
        }
        let novoId = "IND-" + String(maxId + 1).padStart(3, '0');
        aba.appendRow([novoId, p.indicador, p.tipo, p.calculo, "Ativo"]);
        SpreadsheetApp.flush(); return { sucesso: true, msg: "Novo indicador publicado no catálogo." };
    }
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function mudarStatusItemCatalogo(p, identidade) {
  try {
    if (identidade.funcao !== "Admin" && identidade.funcao !== "Owner" && identidade.funcao !== "Diretor") return { sucesso: false, erro: "Acesso negado." };
    const aba = obterBancoDados(p.clienteId).getSheetByName("01A_Catalogo_Metas"); const dados = aba.getDataRange().getValues();
    for (let i = 1; i < dados.length; i++) {
        if (dados[i][0] === p.id) {
            aba.getRange(i + 1, 5).setValue(p.status); SpreadsheetApp.flush(); return { sucesso: true, msg: "Status alterado para " + p.status };
        }
    }
    return { sucesso: false, erro: "Indicador não encontrado." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function excluirItemCatalogo(p, identidade) {
  try {
    if (identidade.funcao !== "Admin" && identidade.funcao !== "Owner" && identidade.funcao !== "Diretor") return { sucesso: false, erro: "Acesso negado." };
    const ss = obterBancoDados(p.clienteId); const abaCat = ss.getSheetByName("01A_Catalogo_Metas"); const dadosCat = abaCat.getDataRange().getValues();

    let nomeIndicador = ""; let linhaDeletar = -1;
    for (let i = 1; i < dadosCat.length; i++) { if (dadosCat[i][0] === p.id) { nomeIndicador = dadosCat[i][1]; linhaDeletar = i + 1; break; } }
    if (linhaDeletar === -1) return { sucesso: false, erro: "Indicador não encontrado." };

    // TRAVA DE SEGURANÇA: Não exclui se já houver lançamentos ou atribuições
    const usoMetas = ss.getSheetByName("01B_Metas_Alvo").getDataRange().getValues().some(r => r[3] === nomeIndicador);
    const usoResultados = ss.getSheetByName("03_Resultados_Diarios").getDataRange().getValues().some(r => r[3] === nomeIndicador);
    const usoSessoes = ss.getSheetByName("02_Sessoes_Feedback").getDataRange().getValues().some(r => r[4] === nomeIndicador);

    if (usoMetas || usoResultados || usoSessoes) return { sucesso: false, erro: "Operação Bloqueada. O indicador já possui metas, resultados ou marcos atrelados. Sugestão: Use a função Inativar." };

    abaCat.deleteRow(linhaDeletar); SpreadsheetApp.flush(); return { sucesso: true, msg: "Indicador removido definitivamente." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}

function excluirMetaAtribuida(p, identidade) {
  try {
    const aba = obterBancoDados(p.clienteId).getSheetByName("01B_Metas_Alvo"); const dados = aba.getDataRange().getValues();
    for (let i = 1; i < dados.length; i++) {
        if (dados[i][0] === p.idMeta) {
            aba.deleteRow(i + 1); SpreadsheetApp.flush(); return { sucesso: true, msg: "Atribuição de meta removida da esteira." };
        }
    }
    return { sucesso: false, erro: "Atribuição não encontrada." };
  } catch(e) { return { sucesso: false, erro: e.message }; }
}
