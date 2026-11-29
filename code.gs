/**
 * ============================================================
 * GAS — Sistema Integrado de Gestão - Escola de Música (MusicSys)
 * Versão: Completa (Multi-perfil + Agenda + CRM + Salas + Despesas + Chat)
 * ============================================================
 */

const SHEET_ID = '1FRtD7cbV2tvK2og4NDkyWi8V_hziyERNZoSh20gG980';
const PASTA_DRIVE_ID = ''; // opcional

const ABA_ALUNOS = 'ALUNOS';
const ABA_MATRICULAS = 'MATRICULAS';
const ABA_PROFESSORES = 'PROFESSORES';
const ABA_AVALIACOES = 'AVALIACOES';
const ABA_PRESENCAS = 'PRESENCAS';
const ABA_CONTEUDOS = 'CONTEUDOS';
const ABA_OBSERVACOES = 'OBSERVACOES';
const ABA_RELATORIOS = 'RELATORIOS';
const ABA_NOTIFICACOES = 'NOTIFICACOES';
const ABA_ARQUIVOS = 'ARQUIVOS';
const ABA_MENSAGENS = 'MENSAGENS';
const ABA_PAGAMENTOS = 'PAGAMENTOS';
const ABA_LOGS = 'LOGS';
const ABA_USUARIOS = 'USUARIOS';
const ABA_BUGS = 'BUGS';
const ABA_CURSOS = 'CURSOS';

// Novas abas do sistema unificado
const ABA_AGENDA = 'AGENDA';
const ABA_SALAS = 'SALAS';
const ABA_CRM = 'CRM';
const ABA_DESPESAS = 'DESPESAS';
const ABA_CONFIG = 'CONFIG';

const ADMIN_PADRAO = {
  nome: 'ADMINISTRADOR',
  usuario: 'admin',
  senha: 'admin123',
  perfil: 'admin'
};

// Perfis cujas ações serão registradas em LOGS
const PERFIS_LOGADOS = new Set(['direcao', 'aluno', 'professor', 'coordenacao', 'admin']);

// ============================================================
// UTILITÁRIOS
// ============================================================
function s(v) { return v === null || v === undefined ? '' : String(v).trim(); }

function respostaJSON(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function dataHoje() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy');
}

function dataHoraAgora() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy HH:mm:ss');
}

function gerarID(prefixo) {
  return (prefixo || 'ID') + '_' + Date.now() + '_' + Math.floor(Math.random() * 10000);
}

function gerarSalt() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}

function hashSenha(senha, salt) {
  const raw = s(senha) + '::' + s(salt);
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return digest.map(function(b) { return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
}

function normalizarChave(str) {
  return s(str).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
}

// ============================================================
// LOGS E BUGS
// ============================================================
function garantirAbaLogs() {
  return garantirAba(ABA_LOGS, ['ID_Log', 'Nome', 'Perfil', 'Data_Hora', 'Acao']);
}

function registrarLog(nome, perfil, acao) {
  try {
    const p = normalizarChave(perfil);
    const permitido = (p === 'erro') || PERFIS_LOGADOS.has(p);
    if (!permitido) return;
    const aba = garantirAbaLogs();
    aba.appendRow([gerarID('LOG'), s(nome) || '—', p || '—', dataHoraAgora(), s(acao)]);
  } catch (e) {
    try { Logger.log('Falha registrarLog: ' + e.message); } catch (e2) {}
  }
}

function logErro(funcao, err) {
  const msg = (err && err.message) ? err.message : String(err);
  try { registrarLog('SISTEMA', 'erro', 'ERRO: ' + funcao + ' — ' + msg); } catch (e) {}
  try { registrarBug(funcao, msg, '', 'SISTEMA'); } catch (e) {}
}

function registrarBug(titulo, descricao, contexto, usuario) {
  try {
    const aba = garantirAba(ABA_BUGS, ['ID_Bug', 'Titulo', 'Descricao', 'Contexto', 'Usuario', 'Data', 'Status']);
    aba.appendRow([gerarID('BUG'), s(titulo) || 'Bug sem título', s(descricao), s(contexto), s(usuario) || 'SISTEMA', dataHoraAgora(), 'ABERTO']);
  } catch (e) {
    try { Logger.log('Falha registrarBug: ' + e.message); } catch (e2) {}
  }
}

// ============================================================
// GERENCIAMENTO DE ABAS
// ============================================================
function getSheet(nome) {
  const sh = SpreadsheetApp.openById(SHEET_ID);
  const aba = sh.getSheetByName(nome);
  if (!aba) throw new Error('Aba não encontrada: ' + nome);
  return aba;
}

function sh_getSheetSafe(nome) {
  try { return SpreadsheetApp.openById(SHEET_ID).getSheetByName(nome); } catch (e) { return null; }
}

function getHeaders(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return [];
  return sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return s(h); });
}

function garantirAba(nome, headersPadrao) {
  const sh = SpreadsheetApp.openById(SHEET_ID);
  let aba = sh.getSheetByName(nome);
  if (!aba) {
    aba = sh.insertSheet(nome);
    if (headersPadrao && headersPadrao.length) {
      aba.appendRow(headersPadrao);
      aba.getRange(1, 1, 1, headersPadrao.length).setFontWeight('bold');
      aba.setFrozenRows(1);
    }
  } else if (aba.getLastRow() === 0 && headersPadrao && headersPadrao.length) {
    aba.appendRow(headersPadrao);
    aba.getRange(1, 1, 1, headersPadrao.length).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}

function garantirAbaUsuarios() {
  return garantirAba(ABA_USUARIOS, ['ID_Usuario', 'Nome', 'Perfil', 'Usuario', 'Senha_Hash', 'Salt', 'Status', 'Data_Criacao', 'Aluno_Vinculado']);
}

function inicializarNovasAbas() {
  garantirAba(ABA_AGENDA, ['ID', 'Data', 'HoraInicio', 'TipoAula', 'AlunoNome', 'ProfessorID', 'ProfessorNome', 'SalaID', 'SalaNome', 'Instrumento', 'StatusPresenca', 'EhReposicao', 'Observacoes']);
  garantirAba(ABA_SALAS, ['ID', 'Nome', 'Capacidade', 'Equipamentos']);
  garantirAba(ABA_CRM, ['ID', 'NomeLead', 'Telefone', 'Instrumento', 'DataExperimental', 'Horario', 'EtapaFunil', 'Data_Cadastro']);
  garantirAba(ABA_DESPESAS, ['ID', 'Data', 'Categoria', 'Descricao', 'Valor']);
  garantirAba(ABA_CONFIG, ['Chave', 'Valor']);
  return { success: true, message: 'Abas AGENDA, SALAS, CRM, DESPESAS e CONFIG verificadas/criadas com sucesso!' };
}

function appendRegistro(sheet, valores) {
  const headers = getHeaders(sheet);
  const linha = headers.map(function(h, i) { return valores[i] !== undefined ? valores[i] : ''; });
  sheet.appendRow(linha);
}

function encontrarLinha(sheet, criterios) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const headers = getHeaders(sheet);
  const valores = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const colIndex = {};
  headers.forEach(function(h, i) { colIndex[h] = i; });
  for (let r = 0; r < valores.length; r++) {
    let match = true;
    for (const campo in criterios) {
      const idx = colIndex[campo];
      if (idx === undefined || normalizarChave(valores[r][idx]) !== normalizarChave(criterios[campo])) {
        match = false; break;
      }
    }
    if (match) return r + 2;
  }
  return -1;
}

function encontrarLinhasFlex(sheet, criterios) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const headers = getHeaders(sheet);
  const valores = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const colIndex = {};
  headers.forEach(function(h, i) { colIndex[h] = i; });
  const out = [];
  for (let r = 0; r < valores.length; r++) {
    let match = true;
    for (const campo in criterios) {
      const idx = colIndex[campo];
      if (idx === undefined || normalizarChave(valores[r][idx]) !== normalizarChave(criterios[campo])) {
        match = false; break;
      }
    }
    if (match) {
      const obj = {};
      headers.forEach(function(h, i) { obj[h] = valores[r][i]; });
      out.push({ linha: r + 2, valores: valores[r], obj: obj });
    }
  }
  return out;
}

function linhaUsuarioPerfil(sheet, usuario, perfil) {
  const alvoU = normalizarChave(usuario);
  const alvoP = normalizarChave(perfil);
  const linhas = encontrarLinhasFlex(sheet, {});
  for (let i = 0; i < linhas.length; i++) {
    if (normalizarChave(linhas[i].obj.Usuario) === alvoU && normalizarChave(linhas[i].obj.Perfil) === alvoP) return linhas[i].linha;
  }
  return -1;
}

// ============================================================
// ADMIN PADRÃO
// ============================================================
function garantirUsuarioPadrao() {
  try {
    const sheet = garantirAbaUsuarios();
    const headers = getHeaders(sheet);
    const existentes = encontrarLinhasFlex(sheet, {}).filter(function(l) {
      return normalizarChave(l.obj.Usuario) === normalizarChave(ADMIN_PADRAO.usuario) &&
             normalizarChave(l.obj.Perfil) === normalizarChave(ADMIN_PADRAO.perfil);
    });
    if (existentes.length > 0) {
      const l = existentes[0];
      const saltAtual = s(l.obj.Salt);
      const hashAtual = s(l.obj.Senha_Hash);
      if (hashAtual !== hashSenha(ADMIN_PADRAO.senha, saltAtual)) {
        const novoSalt = saltAtual || gerarSalt();
        const novoHash = hashSenha(ADMIN_PADRAO.senha, novoSalt);
        const idxHash = headers.indexOf('Senha_Hash'), idxSalt = headers.indexOf('Salt'), idxStatus = headers.indexOf('Status');
        if (idxSalt >= 0) sheet.getRange(l.linha, idxSalt + 1).setValue(novoSalt);
        if (idxHash >= 0) sheet.getRange(l.linha, idxHash + 1).setValue(novoHash);
        if (idxStatus >= 0) sheet.getRange(l.linha, idxStatus + 1).setValue('ATIVO');
      }
      return { criado: false, usuario: ADMIN_PADRAO.usuario };
    }
    const salt = gerarSalt(), hash = hashSenha(ADMIN_PADRAO.senha, salt);
    const valores = headers.map(function(h) {
      switch (h) {
        case 'ID_Usuario': return gerarID('USR');
        case 'Nome': return ADMIN_PADRAO.nome;
        case 'Perfil': return ADMIN_PADRAO.perfil;
        case 'Usuario': return ADMIN_PADRAO.usuario;
        case 'Senha_Hash': return hash;
        case 'Salt': return salt;
        case 'Status': return 'ATIVO';
        case 'Data_Criacao': return dataHoje();
        default: return '';
      }
    });
    appendRegistro(sheet, valores);
    return { criado: true, usuario: ADMIN_PADRAO.usuario };
  } catch (e) {
    logErro('garantirUsuarioPadrao', e);
    return { criado: false, erro: e.message };
  }
}

// ============================================================
// HANDLERS HTTP (doGet / doPost) & ROTEADOR
// ============================================================
function doGet(e) {
  try { garantirUsuarioPadrao(); } catch (err) {}
  try { garantirAbaLogs(); } catch (err) {}
  return respostaJSON({ success: true, message: 'GAS MusicSys ativo', timestamp: new Date().toISOString() });
}

function doPost(e) {
  const inicio = Date.now();
  let acao = 'desconhecida';
  let payload = {};
  try {
    const dados = JSON.parse(e.postData.contents);
    acao = dados.acao || dados.action || 'desconhecida';
    payload = dados.payload || {};
    const resultado = rotear(acao, payload);
    try { registrarLogAcao(acao, payload, resultado, Date.now() - inicio); } catch (err) {}
    return respostaJSON(resultado);
  } catch (err) {
    try { logErro('doPost:' + acao, err); } catch (err2) {}
    return respostaJSON({ success: false, ok: false, error: err.message });
  }
}

function registrarLogAcao(acao, payload, resultado, duracaoMs) {
  try {
    if (acao === 'login') return;
    const perfil = normalizarChave(payload && (payload._logPerfil || payload.perfil) || '');
    if (!PERFIS_LOGADOS.has(perfil)) return;
    const nome = s(payload && (payload._logNome || payload.nome || payload.usuario || payload.professor)) || '—';
    const status = (resultado && resultado.success === false) ? 'FALHA' : 'OK';
    const detalhe = resultado && resultado.error ? ' | Erro: ' + resultado.error : '';
    registrarLog(nome, perfil, acao.toUpperCase() + ': ' + extrairResumoPayload(acao, payload) + ' ' + status + detalhe + ' | ' + duracaoMs + 'ms');
  } catch (e) {}
}

function extrairResumoPayload(acao, p) {
  if (!p) return '';
  switch (acao) {
    case 'salvarAula': return 'data=' + s(p.Data) + ' hora=' + s(p.HoraInicio) + ' aluno=' + s(p.AlunoNome) + ' sala=' + s(p.SalaNome);
    case 'excluirAula': return 'id=' + s(p.id);
    case 'salvarLeadCRM': return 'lead=' + s(p.NomeLead) + ' etapa=' + s(p.EtapaFunil);
    case 'salvarSala': return 'sala=' + s(p.nome || p.Nome);
    case 'salvarDespesa': return 'cat=' + s(p.Categoria) + ' valor=' + s(p.Valor);
    case 'salvarConfiguracoes': return 'escola=' + s(p.NomeEscola);
    case 'salvarAluno': return 'aluno=' + s(p.nome);
    case 'salvarMatricula': return 'aluno=' + s(p.aluno) + ' curso=' + s(p.curso);
    case 'salvarPagamento': return 'aluno=' + s(p.aluno) + ' ref=' + s(p.referencia) + ' status=' + s(p.status);
    default: return Object.keys(p).slice(0, 5).join(',');
  }
}

function rotear(acao, payload) {
  switch (acao) {
    case 'ping': return { success: true, ok: true, message: 'pong', timestamp: new Date().toISOString() };
    case 'login': return loginUsuario(payload);
    case 'registrarLogin':
    case 'logout': return { success: true, ok: true };

    // Usuários
    case 'criarUsuario': return criarUsuario(payload);
    case 'criarUsuarioAluno': return criarUsuarioAluno(payload);
    case 'listarUsuarios': return listarUsuarios(payload);
    case 'listarUsuariosPorLogin': return listarUsuariosPorLogin(payload);
    case 'atualizarSenha': return atualizarSenha(payload);
    case 'adminVerSenha': return adminVerSenha(payload);

    // Acadêmico
    case 'salvarAluno': return salvarAluno(payload);
    case 'atualizarAluno': return atualizarAluno(payload);
    case 'salvarMatricula': return salvarMatricula(payload);
    case 'atualizarMatricula': return atualizarMatricula(payload);
    case 'salvarProfessor': return salvarProfessor(payload);
    case 'atualizarProfessor': return atualizarProfessor(payload);
    case 'salvarValorProfessor': return salvarValorProfessor(payload);
    case 'salvarAvaliacoes': return salvarAvaliacoes(payload);
    case 'salvarPresenca': return salvarPresenca(payload);
    case 'salvarObservacao': return salvarObservacao(payload);
    case 'salvarRelatorio': return salvarRelatorio(payload);
    case 'dadosAlunoCompleto': return dadosAlunoCompleto(payload);
    case 'listarCursos': return listarCursos(payload);
    case 'salvarCurso': return salvarCurso(payload);

    // Financeiro & Notificações
    case 'salvarPagamento': return salvarPagamento(payload);
    case 'listarPagamentos': return listarPagamentos(payload);
    case 'notificarAtraso': return notificarAtraso(payload);
    case 'notificarPagamento': return notificarPagamento(payload);
    case 'listarNotificacoes': return listarNotificacoes(payload);
    case 'listarMensagens': return listarMensagens(payload);
    case 'listarArquivos': return listarArquivos(payload);
    case 'marcarNotificacoesLidas': return marcarNotificacoesLidas(payload);
    case 'enviarMensagemAluno': return enviarMensagemAluno(payload);
    case 'uploadArquivo': return uploadArquivo(payload);

    // Novas Rotas (Agenda, CRM, Salas, Despesas, Config)
    case 'salvarAula': return salvarAula(payload);
    case 'excluirAula': return excluirAula(payload);
    case 'salvarLeadCRM': return salvarLeadCRM(payload);
    case 'salvarSala': return salvarSala(payload);
    case 'salvarDespesa': return salvarDespesa(payload);
    case 'salvarConfiguracoes': return salvarConfiguracoes(payload);
    case 'inicializarBancoDeDados': return inicializarNovasAbas();

    // Admin & Chat
    case 'adminListarLogs': return adminListarLogs(payload);
    case 'adminListarBugs': return adminListarBugs(payload);
    case 'carregarContatosChat': return ChatMod.carregarContatosChat(payload);
    case 'carregarMensagensChat': return ChatMod.carregarMensagensChat(payload);
    case 'enviarMensagemChat': return ChatMod.enviarMensagemChat(payload);
    case 'garantirAdminPadrao': return Object.assign({ success: true }, garantirUsuarioPadrao());

    default: return { success: false, ok: false, error: 'Ação desconhecida: ' + acao };
  }
}

// ============================================================
// LOGIN E USUÁRIOS
// ============================================================
function loginUsuario(payload) {
  try {
    const usuario = s(payload.usuario).toLowerCase();
    const senha = s(payload.senha);
    const perfilSolicitado = s(payload.perfil).toLowerCase();
    if (!usuario || !senha) return { success: false, error: 'Usuário e senha são obrigatórios' };

    try { garantirUsuarioPadrao(); } catch (err) {}
    const sheet = garantirAbaUsuarios();
    const headers = getHeaders(sheet);
    const idxHash = headers.indexOf('Senha_Hash'), idxSalt = headers.indexOf('Salt');

    const linhas = encontrarLinhasFlex(sheet, {}).filter(function(l) {
      return normalizarChave(l.obj.Usuario) === normalizarChave(usuario);
    });
    if (!linhas.length) return { success: false, error: 'Usuário ou senha inválidos' };

    const validos = [];
    linhas.forEach(function(l) {
      if (s(l.obj.Status).toUpperCase() !== 'ATIVO') return;
      const salt = s(l.obj.Salt), hashArm = s(l.obj.Senha_Hash);
      if (!hashArm) return;
      if (hashSenha(senha, salt) === hashArm) { validos.push(l); return; }
      if (hashArm === senha || (!salt && hashSenha(senha, '') === hashArm)) {
        try {
          const novoSalt = salt || gerarSalt();
          if (idxSalt >= 0) sheet.getRange(l.linha, idxSalt + 1).setValue(novoSalt);
          if (idxHash >= 0) sheet.getRange(l.linha, idxHash + 1).setValue(hashSenha(senha, novoSalt));
        } catch (err) {}
        validos.push(l);
      }
    });
    if (!validos.length) return { success: false, error: 'Usuário ou senha inválidos' };

    const doPerfil = validos.find(function(l) { return normalizarChave(l.obj.Perfil) === normalizarChave(perfilSolicitado); });
    if (doPerfil) {
      const pReal = normalizarChave(doPerfil.obj.Perfil);
      if (PERFIS_LOGADOS.has(pReal)) registrarLog(s(doPerfil.obj.Nome), pReal, 'LOGIN: OK usuario=' + usuario);
      return {
        success: true, token: gerarID('TOKEN'), nome: s(doPerfil.obj.Nome).toUpperCase(),
        perfil: pReal, perfilEfetivo: pReal, usuario: s(doPerfil.obj.Usuario),
        alunoVinculado: s(doPerfil.obj.Aluno_Vinculado), expiraEm: Date.now() + 3600000
      };
    }

    const adminValido = validos.find(function(l) { return normalizarChave(l.obj.Perfil) === 'admin'; });
    if (adminValido) {
      registrarLog(s(adminValido.obj.Nome), 'admin', 'LOGIN: OK (admin override -> ' + (perfilSolicitado || 'admin') + ')');
      return {
        success: true, token: gerarID('TOKEN'), nome: s(adminValido.obj.Nome).toUpperCase(),
        perfil: 'admin', perfilEfetivo: perfilSolicitado || 'admin', usuario: s(adminValido.obj.Usuario),
        alunoVinculado: '', expiraEm: Date.now() + 3600000, adminOverride: true
      };
    }

    return { success: false, error: 'Este login não possui o perfil "' + perfilSolicitado + '".' };
  } catch (e) {
    logErro('loginUsuario', e);
    return { success: false, error: e.message };
  }
}

function criarUsuario(payload) {
  const nome = s(payload.nome), perfil = s(payload.perfil).toLowerCase(), usuario = s(payload.usuario).toLowerCase(), senha = s(payload.senha);
  if (!nome || !perfil || !usuario || senha.length < 4) return { success: false, error: 'Dados inválidos (senha mín. 4 caracteres)' };
  const sheet = garantirAbaUsuarios(), headers = getHeaders(sheet);
  if (linhaUsuarioPerfil(sheet, usuario, perfil) > -1) return { success: false, error: 'Usuário já existe para este perfil.' };
  const salt = gerarSalt(), hash = hashSenha(senha, salt), idUser = gerarID('USR');
  appendRegistro(sheet, headers.map(function(h) {
    switch (h) {
      case 'ID_Usuario': return idUser;
      case 'Nome': return nome.toUpperCase();
      case 'Perfil': return perfil;
      case 'Usuario': return usuario;
      case 'Senha_Hash': return hash;
      case 'Salt': return salt;
      case 'Status': return 'ATIVO';
      case 'Data_Criacao': return dataHoje();
      case 'Aluno_Vinculado': return s(payload.alunoVinculado).toUpperCase();
      default: return '';
    }
  }));
  return { success: true, id: idUser, usuario: usuario, perfil: perfil };
}

function criarUsuarioAluno(payload) {
  const nome = s(payload.nome).toUpperCase(), usuario = s(payload.usuario).toLowerCase(), senha = s(payload.senha);
  if (!nome || !usuario || senha.length < 4) return { success: false, error: 'Nome, usuário e senha (mín. 4) obrigatórios' };
  const sheet = garantirAbaUsuarios(), headers = getHeaders(sheet);
  if (linhaUsuarioPerfil(sheet, usuario, 'aluno') > -1) return { success: false, error: 'Login de aluno já existe.' };
  const salt = gerarSalt(), hash = hashSenha(senha, salt), idUser = gerarID('USR');
  appendRegistro(sheet, headers.map(function(h) {
    switch (h) {
      case 'ID_Usuario': return idUser;
      case 'Nome': return nome;
      case 'Perfil': return 'aluno';
      case 'Usuario': return usuario;
      case 'Senha_Hash': return hash;
      case 'Salt': return salt;
      case 'Status': return 'ATIVO';
      case 'Data_Criacao': return dataHoje();
      case 'Aluno_Vinculado': return nome;
      default: return '';
    }
  }));
  registrarLog(nome, 'aluno', 'CRIAR_USUARIO_ALUNO: ' + usuario);
  return { success: true, id: idUser, usuario: usuario };
}

function listarUsuarios() {
  const sheet = garantirAbaUsuarios();
  const usuarios = encontrarLinhasFlex(sheet, {}).map(function(l) {
    return { id: s(l.obj.ID_Usuario), nome: s(l.obj.Nome), perfil: s(l.obj.Perfil), usuario: s(l.obj.Usuario), status: s(l.obj.Status), alunoVinculado: s(l.obj.Aluno_Vinculado), dataCriacao: s(l.obj.Data_Criacao) };
  });
  return { success: true, total: usuarios.length, usuarios: usuarios };
}

function listarUsuariosPorLogin(payload) {
  const u = s(payload.usuario).toLowerCase();
  const res = listarUsuarios();
  const filtrados = res.usuarios.filter(function(x) { return normalizarChave(x.usuario) === normalizarChave(u); });
  return { success: true, total: filtrados.length, usuarios: filtrados };
}

function atualizarSenha(payload) {
  const usuario = s(payload.usuario).toLowerCase(), senhaNova = s(payload.senhaNova), perfil = s(payload.perfil).toLowerCase();
  if (!usuario || senhaNova.length < 4) return { success: false, error: 'Dados inválidos' };
  const sheet = garantirAbaUsuarios(), headers = getHeaders(sheet);
  const alvo = encontrarLinhasFlex(sheet, {}).filter(function(l) {
    return normalizarChave(l.obj.Usuario) === normalizarChave(usuario) && (!perfil || normalizarChave(l.obj.Perfil) === normalizarChave(perfil));
  });
  if (!alvo.length) return { success: false, error: 'Usuário não encontrado' };
  const idxHash = headers.indexOf('Senha_Hash'), idxSalt = headers.indexOf('Salt');
  alvo.forEach(function(l) {
    const novoSalt = gerarSalt();
    if (idxSalt >= 0) sheet.getRange(l.linha, idxSalt + 1).setValue(novoSalt);
    if (idxHash >= 0) sheet.getRange(l.linha, idxHash + 1).setValue(hashSenha(senhaNova, novoSalt));
  });
  return { success: true, message: 'Senha redefinida!' };
}

function adminVerSenha(payload) {
  const sheet = garantirAbaUsuarios();
  const alvo = encontrarLinhasFlex(sheet, {}).find(function(l) {
    return normalizarChave(l.obj.Usuario) === normalizarChave(payload.usuario) && normalizarChave(l.obj.Perfil) === normalizarChave(payload.perfil);
  });
  if (!alvo) return { success: false, error: 'Usuário não encontrado' };
  return { success: true, senha: '(hash) ' + s(alvo.obj.Senha_Hash).substring(0, 16) + '...' };
}

// ============================================================
// ALUNOS, MATRÍCULAS, PROFESSORES, NOTAS, PRESENÇAS
// ============================================================
function salvarAluno(payload) {
  try {
    const sheet = getSheet(ABA_ALUNOS), headers = getHeaders(sheet);
    const nome = s(payload.nome).toUpperCase();
    if (!nome) return { success: false, error: 'Nome obrigatório' };
    const linhaEx = encontrarLinha(sheet, { 'Nome': nome });
    const valores = headers.map(function(h) {
      switch (h) {
        case 'Nome': return nome;
        case 'Data_Nascimento': return s(payload.dataNascimento);
        case 'Responsavel': return s(payload.responsavel).toUpperCase();
        case 'Contato': return s(payload.contato);
        case 'Status': return s(payload.status || 'ATIVO').toUpperCase();
        case 'Data_Cadastro': return dataHoje();
        case 'Mensalidade': return Number(payload.mensalidade) || 0;
        case 'Vencimento': return Number(payload.vencimento) || 10;
        default: return '';
      }
    });
    if (linhaEx > 0) {
      sheet.getRange(linhaEx, 1, 1, headers.length).setValues([valores]);
      return { success: true, message: 'Aluno atualizado' };
    }
    appendRegistro(sheet, valores);
    return { success: true, message: 'Aluno cadastrado' };
  } catch (e) { logErro('salvarAluno', e); return { success: false, error: e.message }; }
}

function atualizarAluno(payload) {
  try {
    const sheet = getSheet(ABA_ALUNOS), headers = getHeaders(sheet);
    const linha = encontrarLinha(sheet, { 'Nome': s(payload.nome).toUpperCase() });
    if (linha < 0) return { success: false, error: 'Aluno não encontrado' };
    const idxM = headers.indexOf('Mensalidade'), idxV = headers.indexOf('Vencimento');
    if (idxM >= 0 && payload.mensalidade !== undefined) sheet.getRange(linha, idxM + 1).setValue(Number(payload.mensalidade) || 0);
    if (idxV >= 0 && payload.vencimento !== undefined) sheet.getRange(linha, idxV + 1).setValue(Number(payload.vencimento) || 10);
    return { success: true };
  } catch (e) { logErro('atualizarAluno', e); return { success: false, error: e.message }; }
}

function salvarMatricula(payload) {
  try {
    const sheet = getSheet(ABA_MATRICULAS), headers = getHeaders(sheet);
    const aluno = s(payload.aluno).toUpperCase(), curso = s(payload.curso).toLowerCase();
    if (!aluno || !curso) return { success: false, error: 'Aluno e curso obrigatórios' };
    appendRegistro(sheet, headers.map(function(h) {
      switch (h) {
        case 'ID_Matricula': return gerarID('MAT');
        case 'Aluno': return aluno;
        case 'Curso': return curso;
        case 'Professor': return s(payload.professor).toUpperCase();
        case 'Data_Matricula': return s(payload.dataMatricula) || dataHoje();
        case 'Ano_Letivo': return s(payload.anoLetivo) || String(new Date().getFullYear());
        case 'Status': return s(payload.status || 'ATIVO').toUpperCase();
        case 'Observacoes': return s(payload.observacoes);
        case 'Mensalidade': return Number(payload.mensalidade) || 0;
        default: return '';
      }
    }));
    return { success: true };
  } catch (e) { logErro('salvarMatricula', e); return { success: false, error: e.message }; }
}

function atualizarMatricula(payload) {
  try {
    const sheet = getSheet(ABA_MATRICULAS), headers = getHeaders(sheet);
    const linhas = encontrarLinhasFlex(sheet, { 'Aluno': s(payload.aluno).toUpperCase(), 'Curso': s(payload.curso).toLowerCase() });
    const idxSt = headers.indexOf('Status');
    linhas.forEach(function(l) { if (idxSt >= 0) sheet.getRange(l.linha, idxSt + 1).setValue(s(payload.status || 'CANCELADO').toUpperCase()); });
    return { success: true };
  } catch (e) { logErro('atualizarMatricula', e); return { success: false, error: e.message }; }
}

function salvarProfessor(payload) {
  try {
    const sheet = getSheet(ABA_PROFESSORES), headers = getHeaders(sheet);
    const nome = s(payload.nome).toUpperCase();
    if (!nome) return { success: false, error: 'Nome obrigatório' };
    appendRegistro(sheet, headers.map(function(h) {
      switch (h) {
        case 'ID_Professor': return s(payload.id) || gerarID('PROF');
        case 'Nome': return nome;
        case 'Tipo': return s(payload.tipo);
        case 'Curso': return s(payload.curso).toLowerCase();
        case 'Telefone': return s(payload.telefone);
        case 'Email': return s(payload.email);
        case 'Status': return 'ATIVO';
        case 'Data_Cadastro': return dataHoje();
        case 'Valor_Hora': return Number(payload.valorHora) || 0;
        default: return '';
      }
    }));
    registrarLog(nome, 'coordenacao', 'SALVAR_PROFESSOR: ' + s(payload.curso));
    return { success: true };
  } catch (e) { logErro('salvarProfessor', e); return { success: false, error: e.message }; }
}

function atualizarProfessor(payload) {
  try {
    const sheet = getSheet(ABA_PROFESSORES), headers = getHeaders(sheet);
    const linha = encontrarLinha(sheet, { 'ID_Professor': s(payload.id) });
    if (linha < 0) return { success: false, error: 'Professor não encontrado' };
    const idx = headers.indexOf('Curso');
    if (idx >= 0) sheet.getRange(linha, idx + 1).setValue(s(payload.curso).toLowerCase());
    return { success: true };
  } catch (e) { logErro('atualizarProfessor', e); return { success: false, error: e.message }; }
}

function salvarValorProfessor(payload) {
  try {
    const sheet = getSheet(ABA_PROFESSORES), headers = getHeaders(sheet);
    const linha = encontrarLinha(sheet, { 'ID_Professor': s(payload.id) });
    if (linha < 0) return { success: false, error: 'Professor não encontrado' };
    const idx = headers.indexOf('Valor_Hora');
    if (idx >= 0) sheet.getRange(linha, idx + 1).setValue(Number(payload.valorHora) || 0);
    return { success: true };
  } catch (e) { logErro('salvarValorProfessor', e); return { success: false, error: e.message }; }
}

function salvarAvaliacoes(payload) {
  try {
    const avals = payload.avaliacoes || [];
    const sheet = getSheet(ABA_AVALIACOES), headers = getHeaders(sheet);
    const idxNota = headers.indexOf('Nota'), idxData = headers.indexOf('Data_Lancamento'), idxProf = headers.indexOf('Professor');
    avals.forEach(function(av) {
      const aluno = s(av.aluno).toUpperCase(), curso = s(av.curso).toLowerCase(), bim = String(Number(av.bimestre) || 1);
      const linhaEx = encontrarLinha(sheet, { 'Aluno': aluno, 'Curso': curso, 'Bimestre': bim });
      if (linhaEx > 0) {
        if (idxNota >= 0) sheet.getRange(linhaEx, idxNota + 1).setValue(Number(av.nota) || 0);
        if (idxData >= 0) sheet.getRange(linhaEx, idxData + 1).setValue(dataHoje());
        if (idxProf >= 0) sheet.getRange(linhaEx, idxProf + 1).setValue(s(av.professor).toUpperCase());
      } else {
        appendRegistro(sheet, headers.map(function(h) {
          switch (h) {
            case 'ID_Avaliacao': return gerarID('AVA');
            case 'Aluno': return aluno;
            case 'Curso': return curso;
            case 'Bimestre': return Number(bim);
            case 'Nota': return Number(av.nota) || 0;
            case 'Data_Lancamento': return dataHoje();
            case 'Professor': return s(av.professor).toUpperCase();
            default: return '';
          }
        }));
      }
    });
    return { success: true };
  } catch (e) { logErro('salvarAvaliacoes', e); return { success: false, error: e.message }; }
}

function salvarPresenca(payload) {
  try {
    const sheet = getSheet(ABA_PRESENCAS), headers = getHeaders(sheet);
    appendRegistro(sheet, headers.map(function(h) {
      switch (h) {
        case 'ID_Presenca': return gerarID('PRES');
        case 'Curso': return s(payload.curso).toLowerCase();
        case 'Data': return s(payload.data);
        case 'Presentes': return (payload.presentes || []).join(', ');
        case 'Faltantes': return (payload.faltantes || []).join(', ');
        case 'Observacao': return s(payload.observacao || payload.conteudo);
        case 'Professor': return s(payload.professor).toUpperCase();
        default: return '';
      }
    }));
    return { success: true };
  } catch (e) { logErro('salvarPresenca', e); return { success: false, error: e.message }; }
}

function salvarObservacao(payload) {
  try {
    const sheet = getSheet(ABA_OBSERVACOES), headers = getHeaders(sheet);
    appendRegistro(sheet, headers.map(function(h) {
      switch (h) {
        case 'ID_Observacao': return gerarID('OBS');
        case 'Curso': return s(payload.curso).toLowerCase();
        case 'Data': return s(payload.data);
        case 'Aluno': return s(payload.aluno).toUpperCase();
        case 'Observacao': return s(payload.observacao);
        case 'Tipo': return s(payload.tipo || 'Neutra');
        case 'Professor': return s(payload.professor).toUpperCase();
        default: return '';
      }
    }));
    return { success: true };
  } catch (e) { logErro('salvarObservacao', e); return { success: false, error: e.message }; }
}

function salvarRelatorio(payload) {
  try {
    const sheet = getSheet(ABA_RELATORIOS), headers = getHeaders(sheet);
    appendRegistro(sheet, headers.map(function(h) {
      switch (h) {
        case 'ID_Relatorio': return gerarID('REL');
        case 'Aluno': return s(payload.aluno).toUpperCase();
        case 'Curso': return s(payload.curso).toLowerCase();
        case 'Bimestre': return s(payload.bimestre);
        case 'Professor': return s(payload.professor).toUpperCase();
        case 'Relatorio': return s(payload.relatorio);
        case 'Data': return s(payload.data) || dataHoje();
        default: return '';
      }
    }));
    return { success: true };
  } catch (e) { logErro('salvarRelatorio', e); return { success: false, error: e.message }; }
}

function salvarPagamento(payload) {
  try {
    const sheet = getSheet(ABA_PAGAMENTOS), headers = getHeaders(sheet);
    const aluno = s(payload.aluno).toUpperCase(), ref = s(payload.referencia);
    if (!aluno) return { success: false, error: 'Aluno obrigatório' };
    const linhas = encontrarLinhasFlex(sheet, { 'Aluno': aluno, 'Referencia': ref });
    const valores = headers.map(function(h) {
      switch (h) {
        case 'Aluno': return aluno;
        case 'Valor': return Number(payload.valor) || 0;
        case 'Vencimento': return Number(payload.vencimento) || 10;
        case 'Status': return s(payload.status || 'PENDENTE').toUpperCase();
        case 'Data_Pagamento': return s(payload.dataPagamento);
        case 'Referencia': return ref;
        default: return '';
      }
    });
    if (linhas.length > 0) sheet.getRange(linhas[0].linha, 1, 1, headers.length).setValues([valores]);
    else appendRegistro(sheet, valores);
    return { success: true };
  } catch (e) { logErro('salvarPagamento', e); return { success: false, error: e.message }; }
}

function listarPagamentos() {
  try {
    const sheet = getSheet(ABA_PAGAMENTOS);
    const pagamentos = encontrarLinhasFlex(sheet, {}).map(function(l) {
      return { aluno: s(l.obj.Aluno), valor: Number(l.obj.Valor) || 0, vencimento: Number(l.obj.Vencimento) || 10, status: s(l.obj.Status), dataPagamento: s(l.obj.Data_Pagamento), referencia: s(l.obj.Referencia) };
    });
    return { success: true, total: pagamentos.length, pagamentos: pagamentos };
  } catch (e) { logErro('listarPagamentos', e); return { success: false, error: e.message }; }
}
// ============================================================
// NOVAS FUNÇÕES — AGENDA INTEGRADA (SALA / PROFESSOR)
// ============================================================
function salvarAula(payload) {
  try {
    const headersPadrao = ['ID', 'Data', 'HoraInicio', 'TipoAula', 'AlunoNome', 'ProfessorID', 'ProfessorNome', 'SalaID', 'SalaNome', 'Instrumento', 'StatusPresenca', 'EhReposicao', 'Observacoes'];
    const sheet = garantirAba(ABA_AGENDA, headersPadrao);
    const headers = getHeaders(sheet);

    const id = s(payload.ID || payload.id) || gerarID('AG');
    const data = s(payload.Data || payload.data);
    const horaInicio = s(payload.HoraInicio || payload.horaInicio);
    if (!data || !horaInicio) return { success: false, error: 'Data e hora de início são obrigatórias.' };

    const ehRep = (payload.EhReposicao === true || s(payload.EhReposicao).toLowerCase() === 'sim') ? 'Sim' : 'Não';
    const valores = headers.map(function(h) {
      switch (h) {
        case 'ID': return id;
        case 'Data': return data;
        case 'HoraInicio': return horaInicio;
        case 'TipoAula': return s(payload.TipoAula || 'Individual');
        case 'AlunoNome': return s(payload.AlunoNome).toUpperCase();
        case 'ProfessorID': return s(payload.ProfessorID);
        case 'ProfessorNome': return s(payload.ProfessorNome).toUpperCase();
        case 'SalaID': return s(payload.SalaID);
        case 'SalaNome': return s(payload.SalaNome);
        case 'Instrumento': return s(payload.Instrumento);
        case 'StatusPresenca': return s(payload.StatusPresenca || 'Agendada');
        case 'EhReposicao': return ehRep;
        case 'Observacoes': return s(payload.Observacoes);
        default: return '';
      }
    });

    const linhaEx = encontrarLinha(sheet, { 'ID': id });
    if (linhaEx > 0) {
      sheet.getRange(linhaEx, 1, 1, headers.length).setValues([valores]);
      return { success: true, ok: true, id: id, message: 'Aula atualizada' };
    }
    appendRegistro(sheet, valores);
    return { success: true, ok: true, id: id, message: 'Aula agendada' };
  } catch (e) {
    logErro('salvarAula', e);
    return { success: false, ok: false, error: e.message };
  }
}

function excluirAula(payload) {
  try {
    const id = s(payload.id || payload.ID);
    if (!id) return { success: false, error: 'ID da aula obrigatório.' };
    const sheet = sh_getSheetSafe(ABA_AGENDA);
    if (!sheet) return { success: false, error: 'Aba AGENDA não encontrada.' };
    const linha = encontrarLinha(sheet, { 'ID': id });
    if (linha < 0) return { success: false, error: 'Aula não encontrada.' };
    sheet.deleteRow(linha);
    return { success: true, ok: true, message: 'Aula excluída' };
  } catch (e) {
    logErro('excluirAula', e);
    return { success: false, ok: false, error: e.message };
  }
}

// ============================================================
// NOVAS FUNÇÕES — CRM (LEADS E EXPERIMENTAIS)
// ============================================================
function salvarLeadCRM(payload) {
  try {
    const headersPadrao = ['ID', 'NomeLead', 'Telefone', 'Instrumento', 'DataExperimental', 'Horario', 'EtapaFunil', 'Data_Cadastro'];
    const sheet = garantirAba(ABA_CRM, headersPadrao);
    const headers = getHeaders(sheet);

    const id = s(payload.ID || payload.id) || gerarID('CRM');
    const nomeLead = s(payload.NomeLead || payload.nome);
    if (!nomeLead) return { success: false, error: 'Nome do interessado obrigatório.' };

    const valores = headers.map(function(h) {
      switch (h) {
        case 'ID': return id;
        case 'NomeLead': return nomeLead;
        case 'Telefone': return s(payload.Telefone);
        case 'Instrumento': return s(payload.Instrumento);
        case 'DataExperimental': return s(payload.DataExperimental);
        case 'Horario': return s(payload.Horario);
        case 'EtapaFunil': return s(payload.EtapaFunil || 'Novo Lead');
        case 'Data_Cadastro': return dataHoje();
        default: return '';
      }
    });

    const linhaEx = encontrarLinha(sheet, { 'ID': id });
    if (linhaEx > 0) sheet.getRange(linhaEx, 1, 1, headers.length).setValues([valores]);
    else appendRegistro(sheet, valores);

    return { success: true, ok: true, id: id, message: 'Lead salvo no CRM' };
  } catch (e) {
    logErro('salvarLeadCRM', e);
    return { success: false, ok: false, error: e.message };
  }
}

// ============================================================
// NOVAS FUNÇÕES — SALAS, DESPESAS E CONFIGURAÇÕES (PIX)
// ============================================================
function salvarSala(payload) {
  try {
    const headersPadrao = ['ID', 'Nome', 'Capacidade', 'Equipamentos'];
    const sheet = garantirAba(ABA_SALAS, headersPadrao);
    const headers = getHeaders(sheet);

    const id = s(payload.id || payload.ID) || gerarID('SALA');
    const nome = s(payload.nome || payload.Nome);
    if (!nome) return { success: false, error: 'Nome da sala obrigatório.' };

    const valores = headers.map(function(h) {
      switch (h) {
        case 'ID': return id;
        case 'Nome': return nome;
        case 'Capacidade': return Number(payload.capacidade || payload.Capacidade) || 1;
        case 'Equipamentos': return s(payload.equipamentos || payload.Equipamentos);
        default: return '';
      }
    });

    const linhaEx = encontrarLinha(sheet, { 'ID': id });
    if (linhaEx > 0) sheet.getRange(linhaEx, 1, 1, headers.length).setValues([valores]);
    else appendRegistro(sheet, valores);

    return { success: true, ok: true, id: id, message: 'Sala salva' };
  } catch (e) {
    logErro('salvarSala', e);
    return { success: false, ok: false, error: e.message };
  }
}

function salvarDespesa(payload) {
  try {
    const headersPadrao = ['ID', 'Data', 'Categoria', 'Descricao', 'Valor'];
    const sheet = garantirAba(ABA_DESPESAS, headersPadrao);
    const headers = getHeaders(sheet);

    const desc = s(payload.Descricao || payload.descricao);
    if (!desc) return { success: false, error: 'Descrição da despesa obrigatória.' };

    appendRegistro(sheet, headers.map(function(h) {
      switch (h) {
        case 'ID': return gerarID('DESP');
        case 'Data': return s(payload.Data || payload.data) || dataHoje();
        case 'Categoria': return s(payload.Categoria || payload.categoria || 'Outros');
        case 'Descricao': return desc;
        case 'Valor': return Number(payload.Valor || payload.valor) || 0;
        default: return '';
      }
    }));

    return { success: true, ok: true, message: 'Despesa registrada' };
  } catch (e) {
    logErro('salvarDespesa', e);
    return { success: false, ok: false, error: e.message };
  }
}

function salvarConfiguracoes(payload) {
  try {
    const sheet = garantirAba(ABA_CONFIG, ['Chave', 'Valor']);
    const ignorar = new Set(['token', '_logPerfil', '_logNome']);

    for (const chave in payload) {
      if (ignorar.has(chave)) continue;
      const valor = s(payload[chave]);
      const linhaEx = encontrarLinha(sheet, { 'Chave': chave });
      if (linhaEx > 0) sheet.getRange(linhaEx, 2).setValue(valor);
      else sheet.appendRow([chave, valor]);
    }
    return { success: true, ok: true, message: 'Configurações salvas' };
  } catch (e) {
    logErro('salvarConfiguracoes', e);
    return { success: false, ok: false, error: e.message };
  }
}

// ============================================================
// NOTIFICAÇÕES, MENSAGENS E ARQUIVOS
// ============================================================
function notificarAtraso(payload) {
  try {
    const sheet = getSheet(ABA_NOTIFICACOES), headers = getHeaders(sheet);
    appendRegistro(sheet, headers.map(function(h) {
      switch (h) {
        case 'ID': return gerarID('NOTIF');
        case 'Aluno': return s(payload.aluno).toUpperCase();
        case 'Tipo': return 'atraso';
        case 'Titulo': return '⚠️ Mensalidade em atraso — ' + s(payload.referencia);
        case 'Descricao': return 'Sua mensalidade de ' + s(payload.referencia) + ' está em atraso.';
        case 'Professor': return 'SISTEMA';
        case 'Lida': return 'NAO';
        case 'Data': return dataHoraAgora();
        default: return '';
      }
    }));
    return { success: true };
  } catch (e) { logErro('notificarAtraso', e); return { success: false, error: e.message }; }
}

function notificarPagamento(payload) {
  try {
    const sheet = getSheet(ABA_NOTIFICACOES), headers = getHeaders(sheet);
    appendRegistro(sheet, headers.map(function(h) {
      switch (h) {
        case 'ID': return gerarID('NOTIF');
        case 'Aluno': return s(payload.aluno).toUpperCase();
        case 'Tipo': return 'pagamento';
        case 'Titulo': return '💰 Pagamento confirmado — ' + s(payload.referencia);
        case 'Descricao': return 'Seu pagamento de R$ ' + Number(payload.valor || 0).toFixed(2) + ' foi confirmado.';
        case 'Professor': return 'SISTEMA';
        case 'Lida': return 'NAO';
        case 'Data': return dataHoraAgora();
        default: return '';
      }
    }));
    return { success: true };
  } catch (e) { logErro('notificarPagamento', e); return { success: false, error: e.message }; }
}

function listarNotificacoes(payload) {
  try {
    const aluno = s(payload.aluno).toUpperCase();
    const linhas = encontrarLinhasFlex(getSheet(ABA_NOTIFICACOES), aluno ? { 'Aluno': aluno } : {});
    return {
      success: true,
      notificacoes: linhas.map(function(l) {
        return { id: s(l.obj.ID), aluno: s(l.obj.Aluno), tipo: s(l.obj.Tipo), titulo: s(l.obj.Titulo), descricao: s(l.obj.Descricao), lida: s(l.obj.Lida).toUpperCase() === 'SIM', data: s(l.obj.Data) };
      })
    };
  } catch (e) { return { success: false, error: e.message }; }
}

function marcarNotificacoesLidas(payload) {
  try {
    const aluno = s(payload.aluno).toUpperCase();
    const sheet = getSheet(ABA_NOTIFICACOES), idxLida = getHeaders(sheet).indexOf('Lida');
    encontrarLinhasFlex(sheet, { 'Aluno': aluno }).forEach(function(l) {
      if (idxLida >= 0) sheet.getRange(l.linha, idxLida + 1).setValue('SIM');
    });
    return { success: true };
  } catch (e) { return { success: false, error: e.message }; }
}

function listarMensagens(payload) {
  try {
    const aluno = s(payload.aluno).toUpperCase();
    const linhas = encontrarLinhasFlex(getSheet(ABA_MENSAGENS), aluno ? { 'Aluno': aluno } : {});
    return {
      success: true,
      mensagens: linhas.map(function(l) {
        return { id: s(l.obj.ID), aluno: s(l.obj.Aluno), curso: s(l.obj.Curso), professor: s(l.obj.Professor), assunto: s(l.obj.Assunto), mensagem: s(l.obj.Mensagem), lida: s(l.obj.Lida).toUpperCase() === 'SIM', data: s(l.obj.Data) };
      })
    };
  } catch (e) { return { success: false, error: e.message }; }
}

function enviarMensagemAluno(payload) {
  try {
    const sheet = getSheet(ABA_MENSAGENS), headers = getHeaders(sheet);
    (payload.destinatarios || []).forEach(function(aluno) {
      appendRegistro(sheet, headers.map(function(h) {
        switch (h) {
          case 'ID': return gerarID('MSG');
          case 'Aluno': return s(aluno).toUpperCase();
          case 'Curso': return s(payload.curso).toLowerCase();
          case 'Professor': return s(payload.professor).toUpperCase();
          case 'Assunto': return s(payload.assunto);
          case 'Mensagem': return s(payload.mensagem);
          case 'Lida': return 'NAO';
          case 'Data': return dataHoraAgora();
          default: return '';
        }
      }));
    });
    return { success: true };
  } catch (e) { logErro('enviarMensagemAluno', e); return { success: false, error: e.message }; }
}

function listarArquivos(payload) {
  try {
    const aluno = s(payload.aluno).toUpperCase();
    const linhas = encontrarLinhasFlex(getSheet(ABA_ARQUIVOS), aluno ? { 'Aluno': aluno } : {});
    return {
      success: true,
      arquivos: linhas.map(function(l) {
        return { id: s(l.obj.ID), aluno: s(l.obj.Aluno), curso: s(l.obj.Curso), professor: s(l.obj.Professor), nome: s(l.obj.Nome_Arquivo), url: s(l.obj.URL), fileId: s(l.obj.File_ID), mensagem: s(l.obj.Mensagem), data: s(l.obj.Data) };
      })
    };
  } catch (e) { return { success: false, error: e.message }; }
}

function uploadArquivo(payload) {
  try {
    const nomeArquivo = s(payload.nomeArquivo), base64 = s(payload.file);
    const mimeType = s(payload.mimeType) || 'application/octet-stream';
    const destinatarios = JSON.parse(s(payload.destinatarios) || '[]');
    if (!nomeArquivo || !base64) return { success: false, error: 'Arquivo inválido' };

    const blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, nomeArquivo);
    const pasta = PASTA_DRIVE_ID ? DriveApp.getFolderById(PASTA_DRIVE_ID) : DriveApp.getRootFolder();
    const file = pasta.createFile(blob);
    const url = file.getUrl(), fileId = file.getId();

    const sheet = getSheet(ABA_ARQUIVOS), headers = getHeaders(sheet);
    destinatarios.forEach(function(aluno) {
      appendRegistro(sheet, headers.map(function(h) {
        switch (h) {
          case 'ID': return gerarID('ARQ');
          case 'Aluno': return s(aluno).toUpperCase();
          case 'Curso': return s(payload.curso).toLowerCase();
          case 'Professor': return s(payload.professor).toUpperCase();
          case 'Nome_Arquivo': return nomeArquivo;
          case 'URL': return url;
          case 'File_ID': return fileId;
          case 'Mensagem': return s(payload.mensagem);
          case 'Data': return dataHoraAgora();
          default: return '';
        }
      }));
    });
    return { success: true, url: url, fileId: fileId };
  } catch (e) { logErro('uploadArquivo', e); return { success: false, error: e.message }; }
}

// ============================================================
// DADOS COMPLETOS DO ALUNO, CURSOS, LOGS E BUGS
// ============================================================
function dadosAlunoCompleto(payload) {
  try {
    const nome = s(payload.nome).toUpperCase();
    const alSheet = getSheet(ABA_ALUNOS);
    const linha = encontrarLinha(alSheet, { 'Nome': nome });
    if (linha < 0) return { success: false, error: 'Aluno não encontrado' };
    const alHeaders = getHeaders(alSheet), alVals = alSheet.getRange(linha, 1, 1, alHeaders.length).getValues()[0];
    const alObj = {}; alHeaders.forEach(function(h, i) { alObj[h] = alVals[i]; });

    return {
      success: true,
      aluno: { nome: s(alObj.Nome), dataNascimento: s(alObj.Data_Nascimento), responsavel: s(alObj.Responsavel), contato: s(alObj.Contato), status: s(alObj.Status), mensalidade: Number(alObj.Mensalidade) || 0, vencimento: Number(alObj.Vencimento) || 10 },
      matriculas: encontrarLinhasFlex(getSheet(ABA_MATRICULAS), { 'Aluno': nome }).map(function(l) { return { curso: s(l.obj.Curso), professor: s(l.obj.Professor), status: s(l.obj.Status), dataMatricula: s(l.obj.Data_Matricula), anoLetivo: s(l.obj.Ano_Letivo), mensalidade: Number(l.obj.Mensalidade) || 0 }; }),
      avaliacoes: encontrarLinhasFlex(getSheet(ABA_AVALIACOES), { 'Aluno': nome }).map(function(l) { return { curso: s(l.obj.Curso), bimestre: Number(l.obj.Bimestre) || 1, nota: Number(l.obj.Nota) || 0, professor: s(l.obj.Professor), dataLancamento: s(l.obj.Data_Lancamento) }; }),
      relatorios: encontrarLinhasFlex(getSheet(ABA_RELATORIOS), { 'Aluno': nome }).map(function(l) { return { curso: s(l.obj.Curso), bimestre: s(l.obj.Bimestre), professor: s(l.obj.Professor), relatorio: s(l.obj.Relatorio), data: s(l.obj.Data), visto: s(l.obj.Visto) }; }),
      arquivos: listarArquivos({ aluno: nome }).arquivos || [],
      mensagens: listarMensagens({ aluno: nome }).mensagens || []
    };
  } catch (e) { logErro('dadosAlunoCompleto', e); return { success: false, error: e.message }; }
}

function listarCursos() {
  const sheet = sh_getSheetSafe(ABA_CURSOS);
  if (!sheet) return { success: true, cursos: [] };
  return { success: true, cursos: encontrarLinhasFlex(sheet, {}).map(function(l) { return { id: s(l.obj.ID), nome: s(l.obj.Nome), tipo: s(l.obj.Tipo), ativo: s(l.obj.Ativo).toUpperCase() === 'SIM' }; }) };
}

function salvarCurso(payload) {
  const sheet = garantirAba(ABA_CURSOS, ['ID', 'Nome', 'Tipo', 'Ativo']);
  appendRegistro(sheet, [s(payload.id) || gerarID('CUR'), s(payload.nome), s(payload.tipo), payload.ativo === false ? 'NAO' : 'SIM']);
  return { success: true };
}

function adminListarLogs(payload) {
  try {
    const limite = Number(payload.limite) || 200;
    const sheet = garantirAbaLogs(), lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, logs: [] };
    const headers = getHeaders(sheet), start = Math.max(2, lastRow - limite + 1);
    const logs = sheet.getRange(start, 1, lastRow - start + 1, headers.length).getValues().map(function(row) {
      const obj = {}; headers.forEach(function(h, i) { obj[h] = row[i]; });
      return { id: s(obj.ID_Log), data: s(obj.Data_Hora), usuario: s(obj.Nome), perfil: s(obj.Perfil), acao: s(obj.Acao) };
    }).reverse();
    return { success: true, logs: logs };
  } catch (e) { return { success: false, error: e.message }; }
}

function adminListarBugs() {
  const sheet = sh_getSheetSafe(ABA_BUGS);
  if (!sheet) return { success: true, bugs: [] };
  return { success: true, bugs: encontrarLinhasFlex(sheet, {}).map(function(l) { return { id: s(l.obj.ID_Bug), titulo: s(l.obj.Titulo), descricao: s(l.obj.Descricao), usuario: s(l.obj.Usuario), data: s(l.obj.Data), status: s(l.obj.Status) }; }).reverse() };
}

// =========================================================
// CHAT INTERNO - BACKEND
// =========================================================
var ChatMod = (function () {
  var SHEET_NAME = 'Chat';
  var HEADERS = ['ID','Timestamp','DeUsuario','DePerfil','DeNome','ParaUsuario','ParaPerfil','ParaNome','Mensagem','Lida','LidaEm'];

  function getChatSheet() {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName(SHEET_NAME) || ss.getSheetByName('CHAT');
    if (!sh) { sh = ss.insertSheet(SHEET_NAME); sh.appendRow(HEADERS); sh.getRange(1,1,1,HEADERS.length).setFontWeight('bold'); sh.setFrozenRows(1); }
    return sh;
  }

  function normPerfil(p) { return String(p == null ? '' : p).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,''); }
  function isLida(v) { return v === true || ['true','sim','1','yes'].indexOf(String(v == null ? '' : v).trim().toLowerCase()) >= 0; }
  function podeConversar(pa, pb) { return !(normPerfil(pa) === 'aluno' && normPerfil(pb) === 'aluno'); }

  function getUsuariosChat() {
    var sh = garantirAbaUsuarios();
    var data = sh.getDataRange().getValues();
    if (data.length < 2) return [];
    var headers = data[0].map(function(h){ return normalizarChave(h); });
    var iU = headers.indexOf('usuario'), iN = headers.indexOf('nome'), iP = headers.indexOf('perfil'), iS = headers.indexOf('status');
    var prio = { admin:10, direcao:9, coordenacao:8, secretaria:7, financeiro:6, professor:5, aluno:1 };
    var mapa = {};
    for (var r = 1; r < data.length; r++) {
      var u = String(data[r][iU] || '').trim().toLowerCase();
      if (!u) continue;
      if (iS >= 0 && normalizarChave(data[r][iS]) === 'inativo') continue;
      var p = normPerfil(data[r][iP]), n = String(data[r][iN] || u).trim(), peso = prio[p] || 0;
      if (!mapa[u] || peso > mapa[u]._peso) mapa[u] = { usuario: u, nome: n, perfil: p, _peso: peso };
    }
    return Object.keys(mapa).map(function(k){ var x = mapa[k]; delete x._peso; return x; });
  }

  function carregarContatosChat(payload) {
    try {
      var usuario = String((payload && payload.usuario) || '').trim().toLowerCase();
      var perfil = String((payload && payload.perfil) || '').trim();
      if (!usuario) return { success: false, ok: false, erro: 'Usuário não informado.' };
      var contatos = getUsuariosChat().filter(function(u){ return u.usuario !== usuario && podeConversar(perfil, u.perfil); });
      var data = getChatSheet().getDataRange().getValues(), unread = {}, total = 0;
      for (var r = 1; r < data.length; r++) {
        if (String(data[r][5] || '').toLowerCase() === usuario && !isLida(data[r][9])) {
          var deU = String(data[r][2] || '').toLowerCase();
          unread[deU] = (unread[deU] || 0) + 1; total++;
        }
      }
      contatos = contatos.map(function(c){ return { usuario: c.usuario, nome: c.nome, perfil: c.perfil, naoLidas: unread[c.usuario] || 0 }; })
        .sort(function(a,b){ return a.nome.localeCompare(b.nome, 'pt-BR', { sensitivity:'base' }); });
      return { success: true, ok: true, contatos: contatos, totalNaoLidas: total };
    } catch (e) { return { success: false, ok: false, erro: e.message }; }
  }

  function carregarMensagensChat(payload) {
    try {
      var u1 = String((payload && payload.usuario) || '').trim().toLowerCase();
      var u2 = String((payload && payload.contatoUsuario) || '').trim().toLowerCase();
      var sh = getChatSheet(), data = sh.getDataRange().getValues(), msgs = [], updates = [];
      for (var r = 1; r < data.length; r++) {
        var deU = String(data[r][2] || '').toLowerCase(), paraU = String(data[r][5] || '').toLowerCase();
        var mA = (deU === u1 && paraU === u2), mB = (deU === u2 && paraU === u1);
        if (!mA && !mB) continue;
        var ts = data[r][1];
        msgs.push({ id: data[r][0], timestamp: (ts instanceof Date) ? ts.toISOString() : String(ts || ''), deUsuario: data[r][2], paraUsuario: data[r][5], mensagem: data[r][8], lida: isLida(data[r][9]), minha: mA });
        if (payload.marcarLidas && mB && !isLida(data[r][9])) updates.push(r + 1);
      }
      if (updates.length) {
        var now = new Date();
        updates.forEach(function(rowIdx){ sh.getRange(rowIdx, 10).setValue(true); sh.getRange(rowIdx, 11).setValue(now); });
      }
      return { success: true, ok: true, mensagens: msgs };
    } catch (e) { return { success: false, ok: false, erro: e.message }; }
  }

  function enviarMensagemChat(payload) {
    try {
      var p = payload || {};
      if (!p.deUsuario || !p.paraUsuario || !p.mensagem) return { success: false, ok: false, erro: 'Dados incompletos.' };
      if (!podeConversar(p.dePerfil, p.paraPerfil)) return { success: false, ok: false, erro: 'Conversa não permitida.' };
      var id = Utilities.getUuid(), agora = new Date();
      getChatSheet().appendRow([id, agora, p.deUsuario, p.dePerfil, p.deNome || p.deUsuario, p.paraUsuario, p.paraPerfil, p.paraNome || p.paraUsuario, p.mensagem, false, '']);
      return { success: true, ok: true, id: id, timestamp: agora.toISOString() };
    } catch (e) { return { success: false, ok: false, erro: e.message }; }
  }

  return { carregarContatosChat: carregarContatosChat, carregarMensagensChat: carregarMensagensChat, enviarMensagemChat: enviarMensagemChat };
})();
