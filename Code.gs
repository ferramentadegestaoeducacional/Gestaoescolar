/**
 * Painel de Relatórios – Censo Escolar (Web App com login, perfil MASTER e compartilhamento)
 *
 * Arquivos do projeto: Code.gs · login.html · painel.html · admin.html · app.html
 *  - login.html  : tela de acesso (única página pública)
 *  - painel.html : Painel de Relatórios (entregue só depois do login)
 *  - admin.html  : módulo Compartilhar / Usuários / Auditoria (entregue SÓ ao MASTER)
 *  - app.html    : sistema de conferência idade × etapa (regras e cálculos originais)
 *
 * Segurança:
 *  - senhas guardadas só como hash (SHA-256 com sal, 2.000 voltas); ninguém recebe senha temporária:
 *    o MASTER define a própria senha no menu da planilha e cada usuário cria a sua no primeiro acesso;
 *  - bloqueio de 15 min após 5 erros; sessão de 6 h no servidor;
 *  - cada compartilhamento é uma CÓPIA já filtrada por escola numa aba oculta; quem recebe só lê essa cópia;
 *  - toda função de administração confere no servidor se a sessão é do MASTER;
 *  - modo manutenção: o MASTER liga/desliga (ou agenda); usuários e convidados são barrados NO SERVIDOR, o MASTER continua entrando.
 */
var DIAS_PRIMEIRO_ACESSO = 7;
var SESSAO_SEG = 6 * 60 * 60, MAX_FALHAS = 5, BLOQUEIO_SEG = 15 * 60, ITER = 2000, MAX_LINHAS = 60000, TZ = 'America/Belem';
var NOME = { U: '_usuarios', C: '_compart', A: '_auditoria', S: '_snap_' };
var CAB = {
  U: ['id', 'login', 'nome', 'perfil', 'salt', 'hash', 'ativo', 'trocar', 'ver', 'criado', 'ultimo', 'liberaAte'],
  C: ['id', 'nome', 'cfg', 'criadoPor', 'criadoEm', 'atualizadoEm', 'validade', 'status', 'codSal', 'codHash', 'nEscolas', 'nAlunos', 'nTurmas', 'nLinhas'],
  A: ['dataHora', 'login', 'evento', 'detalhe']
};
var VERSAO = '2026-12-15.3';
var CONFERIR_ARQUIVOS = true;  // se algum dia a conferência atrapalhar, troque para false e publique uma Nova versão
var ARQUIVOS = ['login', 'painel', 'admin', 'app'];
/** Trechos que só existem na versão atual de cada arquivo (a conferência não depende de comentários, que o editor pode remover). */
var ASSINATURAS = {
  login: ['cardLogin', 'cardManut', 'criarSenha'],
  painel: ['window.PAINEL', 'peiind', 'bannerTop'],
  admin: ['salvaMan', 'peiind', 'orient('],
  app: ['eicss', 'SNAPABAS', 'peiind']
};
var ABAS_OK = ['validacao', 'geral', 'anexos', 'alunos', 'pareceres', 'pindiv', 'pdesc', 'pei', 'peiind', 'peidesc', 'risco', 'resumo', 'testes', 'saeb', 'oficio', 'roteiro', 'bi'];

/* ====================== páginas e menu ====================== */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('login')
    .setTitle('Painel de Relatórios – Censo Escolar')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Censo – Painel')
    .addItem('Instalar / verificar', 'menuInstalar')
    .addItem('Definir ou redefinir a senha do MASTER', 'menuRedefinirMaster')
    .addItem('Verificar arquivos do projeto', 'menuVerificar')
    .addToUi();
}
function ui_() { try { return SpreadsheetApp.getUi(); } catch (e) { throw new Error('Use o menu da planilha.'); } }

/** Cria as abas internas (executar uma vez). A senha do MASTER é definida pelo menu da planilha. */
function instalar() {
  instalar_();
  Logger.log('Abas criadas. Agora abra a planilha e use o menu Censo – Painel > Definir ou redefinir a senha do MASTER.');
}
function menuInstalar() {
  var ui = ui_(); instalar_();
  var m = achaLogin_('master');
  if (m && m.hash) ui.alert('Instalação já feita', 'As abas e o usuário MASTER já existem. Para trocar a senha do MASTER, use "Definir ou redefinir a senha do MASTER".', ui.ButtonSet.OK);
  else definirSenhaMaster_(ui);
}
function menuRedefinirMaster() { var ui = ui_(); instalar_(); definirSenhaMaster_(ui); }
function definirSenhaMaster_(ui) {
  var r1 = ui.prompt('Senha do MASTER', 'Digite a senha do administrador (usuário "master"): 6 números. Ela aparece na tela enquanto você digita.', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  var s1 = r1.getResponseText(), pol = politica_(s1, 'master', 'MASTER');
  if (pol) { ui.alert(pol); return; }
  var r2 = ui.prompt('Senha do MASTER', 'Digite a senha de novo para confirmar:', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  if (r2.getResponseText() !== s1) { ui.alert('As senhas não são iguais. Nada foi alterado.'); return; }
  var u = achaLogin_('master') || { id: 'u' + Utilities.getUuid().slice(0, 8), login: 'master', nome: 'Administrador MASTER', perfil: 'MASTER', ativo: 'SIM', ver: '0', criado: agora_(), ultimo: '', liberaAte: '' };
  u.salt = Utilities.getUuid(); u.hash = hashSenha_(s1, u.salt); u.trocar = 'NAO'; u.ativo = 'SIM'; u.liberaAte = ''; u.ver = String(Number(u.ver || 0) + 1);
  gravaUsuario_(u); audit_('master', 'MASTER_SENHA_DEFINIDA', 'pelo menu da planilha');
  ui.alert('Pronto', 'Senha do MASTER definida. Entre com o usuário "master" e esta senha. As sessões abertas foram encerradas.', ui.ButtonSet.OK);
}
function instalar_() { aba_(NOME.U, CAB.U); aba_(NOME.C, CAB.C); aba_(NOME.A, CAB.A); }

/* ====================== autenticação ====================== */
function entrar(login, senha) {
  login = String(login || '').trim().toLowerCase(); senha = String(senha || '');
  if (!login || !senha) return { ok: false, msg: 'Informe usuário e senha.' };
  var cache = CacheService.getScriptCache(), kf = 'F_' + sha_(login).slice(0, 32), f = Number(cache.get(kf) || 0);
  if (f >= MAX_FALHAS) { audit_(login, 'LOGIN_BLOQUEADO', ''); return { ok: false, msg: 'Muitas tentativas. Aguarde 15 minutos e tente de novo.' }; }
  var u = achaLogin_(login), ok = false;
  if (manutEfetiva_() && !(u && u.perfil === 'MASTER')) { audit_(login, 'LOGIN_MANUTENCAO', ''); return { ok: false, manut: true, msg: 'O sistema está em manutenção.', status: statusPublico_() }; }
  if (u && u.ativo === 'SIM' && !u.hash && u.liberaAte && String(u.liberaAte) >= hoje_())
    return { ok: false, primeiro: true, login: u.login, msg: 'Este é o seu primeiro acesso. Crie a sua senha para continuar.' };
  if (u && u.hash) ok = u.ativo === 'SIM' && hashSenha_(senha, u.salt) === u.hash; else hashSenha_(senha, 'x');
  if (!ok) { cache.put(kf, String(f + 1), BLOQUEIO_SEG); audit_(login, 'LOGIN_FALHA', ''); return { ok: false, msg: 'Usuário ou senha incorretos.' }; }
  cache.remove(kf); u.ultimo = agora_(); gravaUsuario_(u); audit_(login, 'LOGIN_OK', '');
  var s = criaSessao_({ uid: u.id, login: u.login, nome: u.nome, perfil: u.perfil, ver: u.ver, pend: u.trocar === 'SIM' ? 1 : 0 });
  return { ok: true, token: s.token, perfil: u.perfil, nome: u.nome, trocar: u.trocar === 'SIM' };
}
/** Primeiro acesso: a própria pessoa cria a senha (usuário cadastrado pelo MASTER, dentro do prazo). Já entra no sistema. */
function criarSenha(login, senha) {
  login = String(login || '').trim().toLowerCase(); senha = String(senha || '');
  var geral = 'Não foi possível criar a senha. Confira o usuário digitado ou peça à Secretaria para liberar o seu primeiro acesso.';
  var cache = CacheService.getScriptCache(), kf = 'P_' + sha_(login).slice(0, 32), f = Number(cache.get(kf) || 0), g = Number(cache.get('PG') || 0);
  if (f >= MAX_FALHAS || g >= 40) return { ok: false, msg: 'Muitas tentativas. Aguarde 15 minutos e tente de novo.' };
  var u = achaLogin_(login);
  if (manutEfetiva_() && !(u && u.perfil === 'MASTER')) { audit_(login, 'LOGIN_MANUTENCAO', ''); return { ok: false, manut: true, msg: 'O sistema está em manutenção.', status: statusPublico_() }; }
  if (!(u && u.ativo === 'SIM' && !u.hash && u.liberaAte && String(u.liberaAte) >= hoje_())) {
    cache.put(kf, String(f + 1), BLOQUEIO_SEG); cache.put('PG', String(g + 1), BLOQUEIO_SEG); audit_(login, 'PRIMEIRO_ACESSO_NEGADO', ''); return { ok: false, msg: geral };
  }
  var pol = politica_(senha, u.login, u.perfil); if (pol) return { ok: false, msg: pol };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    u = usuario_(u.id);
    if (!u || u.hash) return { ok: false, msg: geral };
    u.salt = Utilities.getUuid(); u.hash = hashSenha_(senha, u.salt); u.trocar = 'NAO'; u.liberaAte = ''; u.ultimo = agora_(); gravaUsuario_(u);
  } finally { lock.releaseLock(); }
  audit_(u.login, 'PRIMEIRO_ACESSO', 'senha criada pelo próprio usuário');
  var s = criaSessao_({ uid: u.id, login: u.login, nome: u.nome, perfil: u.perfil, ver: u.ver, pend: 0 });
  return { ok: true, token: s.token, perfil: u.perfil, nome: u.nome, trocar: false, novo: true };
}
/** Regra única de senha: exatamente 6 números. Sem exigir letras nem mais caracteres; só barra as combinações mais fáceis de adivinhar. */
function politica_(senha, login, perfil) {
  senha = String(senha || '');
  if (!/^\d{6}$/.test(senha)) return 'A senha deve ter exatamente 6 números (somente dígitos).';
  if (senha === String(login || '')) return 'A senha não pode ser igual ao seu usuário.';
  if (senhaFraca_(senha)) return 'Essa senha é fácil de adivinhar (como 123456 ou 000000). Escolha outros 6 números.';
  return '';
}
function senhaFraca_(s) {
  if (/^(\d)\1{5}$/.test(s)) return true;                                  // 000000, 111111…
  if ('0123456789'.indexOf(s) >= 0 || '9876543210'.indexOf(s) >= 0) return true; // 123456, 234567, 654321…
  if (/^(\d\d)\1\1$/.test(s) || /^(\d\d\d)\1$/.test(s)) return true;      // 121212, 123123
  return ['567890', '098765', '112233', '123321', '102030', '010203', '147258', '159753', '258369', '696969', '142536', '121314', '111222', '222333', '123000', '000123', '654654', '456456'].indexOf(s) >= 0;
}
function entrarCodigo(codigo) {
  if (manutEfetiva_()) { audit_('(código)', 'LOGIN_MANUTENCAO', ''); return { ok: false, manut: true, msg: 'O sistema está em manutenção.', status: statusPublico_() }; }
  codigo = String(codigo || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  var cache = CacheService.getScriptCache(), f = Number(cache.get('FC') || 0);
  if (f >= 10) { audit_('(código)', 'CODIGO_BLOQUEADO', ''); return { ok: false, msg: 'Muitas tentativas. Aguarde 15 minutos e tente de novo.' }; }
  var achou = null;
  if (codigo.length >= 6) compartLista_().forEach(function (c) {
    var cfg = cfgDe_(c);
    if (!achou && cfg.dest && cfg.dest.tipo === 'codigo' && c.codHash && c.status === 'ATIVO' && !expirado_(c) && hashSenha_(codigo, c.codSal) === c.codHash) achou = c;
  });
  if (!achou) { cache.put('FC', String(f + 1), BLOQUEIO_SEG); audit_('(código)', 'CODIGO_FALHA', ''); return { ok: false, msg: 'Código inválido, pausado ou vencido.' }; }
  audit_('(código ' + achou.nome + ')', 'CODIGO_OK', achou.id);
  var s = criaSessao_({ uid: '', login: 'convidado', nome: 'Convidado', perfil: 'CONVIDADO', ver: '0', pend: 0, share: achou.id });
  return { ok: true, token: s.token, perfil: 'CONVIDADO', nome: 'Convidado', trocar: false };
}
function trocarSenha(token, atual, nova) {
  var s = sessao_(token);
  if (!s.uid) throw new Error('Este acesso não tem senha.');
  var u = usuario_(s.uid);
  if (hashSenha_(String(atual || ''), u.salt) !== u.hash) throw new Error('Senha atual incorreta.');
  nova = String(nova || '');
  var pol = politica_(nova, u.login, u.perfil); if (pol) throw new Error(pol);
  if (nova === String(atual)) throw new Error('A nova senha deve ser diferente da atual.');
  u.salt = Utilities.getUuid(); u.hash = hashSenha_(nova, u.salt); u.trocar = 'NAO'; gravaUsuario_(u);
  s.pend = 0; guardaSessao_(token, s); audit_(u.login, 'TROCA_SENHA', '');
  return { ok: true };
}
function sair(token) { if (token) CacheService.getScriptCache().remove('S_' + limpaTok_(token)); return true; }

/* ====================== entrega do sistema ====================== */
/** Lê um arquivo HTML do projeto e confere se é o arquivo certo desta versão (evita colar um arquivo no lugar de outro). */
function arquivo_(nome) {
  var c;
  try { c = HtmlService.createHtmlOutputFromFile(nome).getContent(); }
  catch (e) { throw new Error('Falta o arquivo HTML "' + nome + '" no projeto do Apps Script. Crie um arquivo HTML com exatamente esse nome (sem ".html") e cole o conteúdo correspondente.'); }
  if (!CONFERIR_ARQUIVOS) return c;
  var r = confereArquivo_(nome, c);
  if (r.ok) return c;
  throw new Error('O arquivo HTML "' + nome + '" ' + r.motivo + '. Cole de novo o arquivo "' + nome + '" mais recente, salve, publique uma Nova versão da implantação e use o menu Censo – Painel > Verificar arquivos do projeto.');
}
/** Devolve {ok, motivo}. Aceita o marcador de versão exato; se o marcador sumiu, aceita quando todos os trechos da versão atual estão presentes. */
function confereArquivo_(nome, c) {
  if (c.indexOf('ARQUIVO:' + nome + '@' + VERSAO) >= 0) return { ok: true, via: 'marcador' };
  var outro = '';
  ARQUIVOS.forEach(function (n) { if (n !== nome && c.indexOf('ARQUIVO:' + n + '@') >= 0) outro = n; });
  if (outro) return { ok: false, motivo: 'está com o conteúdo do arquivo "' + outro + '" (foi colado no lugar errado)' };
  var mv = new RegExp('ARQUIVO:' + nome + '@([0-9.\\-]+)').exec(c);
  if (mv) return { ok: false, motivo: 'é da versão ' + mv[1] + ', mas o sistema espera a versão ' + VERSAO };
  var falta = ASSINATURAS[nome].filter(function (s) { return c.indexOf(s) < 0; });
  if (!falta.length) return { ok: true, via: 'conteúdo' };
  ARQUIVOS.forEach(function (n) { if (n !== nome && !outro && ASSINATURAS[n].every(function (s) { return c.indexOf(s) >= 0; })) outro = n; });
  if (outro) return { ok: false, motivo: 'está com o conteúdo do arquivo "' + outro + '" (foi colado no lugar errado)' };
  return { ok: false, motivo: 'é de uma versão antiga ou está incompleto (' + Math.round(c.length / 1024) + ' KB lidos; não encontrei: ' + falta.join(', ') + ')' };
}
function menuVerificar() {
  var ui = ui_(), linhas = ['Versão do código: ' + VERSAO], tudo = true;
  ARQUIVOS.forEach(function (n) {
    try { var c = arquivo_(n), v = confereArquivo_(n, c); linhas.push('OK      ' + n + '.html  (' + Math.round(c.length / 1024) + ' KB' + (v.via === 'conteúdo' ? '; marcador de versão ausente, mas o conteúdo é o atual' : '') + ')'); }
    catch (e) { tudo = false; linhas.push('ERRO    ' + n + '.html  →  ' + e.message); }
  });
  var m = achaLogin_('master');
  linhas.push(m && m.hash ? 'OK      usuário MASTER com senha definida' : 'ERRO    MASTER sem senha: use "Definir ou redefinir a senha do MASTER"');
  if (!(m && m.hash)) tudo = false;
  ui.alert(tudo ? 'Tudo certo' : 'Há problemas para corrigir', linhas.join('\n\n'), ui.ButtonSet.OK);
}

function abrirSistema(token) {
  var s = sessao_(token);
  if (s.pend) return { ok: false, pend: true, msg: 'Troque a senha temporária para continuar.' };
  if (s.perfil !== 'MASTER' && manutEfetiva_()) throw new Error('MANUTENCAO: O sistema está em manutenção.');
  var out = {
    ok: true, perfil: s.perfil, nome: s.nome, login: s.login, versao: VERSAO,
    html: arquivo_('painel'),
    app: arquivo_('app')
  };
  if (s.perfil === 'MASTER') { out.adm = arquivo_('admin'); out.manut = manutEstado_(); try { out.url = ScriptApp.getService().getUrl(); } catch (e) { out.url = ''; } }
  else out.compart = meusCompart_(s);
  return ret_(out);
}
function listarMeus(token) { var s = semPend_(token); return { ok: true, compart: meusCompart_(s) }; }
function abrirCompartilhamento(token, id) {
  var s = semPend_(token), c = compart_(id);
  if (!c || !podeVer_(s, c)) throw new Error('Compartilhamento indisponível (pausado, vencido ou sem permissão).');
  var cfg = cfgDe_(c), sh = ss_().getSheetByName(NOME.S + c.id), rows = [];
  if (sh && sh.getLastRow() > 0) rows = sh.getRange(1, 1, sh.getLastRow(), 8).getValues().map(function (r) { return r.map(txt_); });
  audit_(s.login, 'ABRIR_COMPART', c.nome + ' (' + c.id + ')');
  return ret_({ ok: true, meta: metaPublica_(c), rows: rows, app: cfg.app || {}, config: cfg.config || null, marca: s.nome + ' · ' + s.login + ' · ' + agora_() });
}
function registrarUso(token, id, aba) {
  var s = semPend_(token); audit_(s.login, 'ABRIR_RELATORIO', String(aba || '').slice(0, 30) + ' em ' + String(id || '').slice(0, 20)); return true;
}

/* ====================== administração (somente MASTER) ====================== */
function admListar(token) {
  exigirMaster_(token);
  var us = usuarios_().map(function (u) { return { id: u.id, login: u.login, nome: u.nome, perfil: u.perfil, ativo: u.ativo === 'SIM', pendente: !u.hash, liberaAte: u.liberaAte || '', venceu: !u.hash && (!u.liberaAte || String(u.liberaAte) < hoje_()), criado: u.criado, ultimo: u.ultimo }; });
  var cs = compartLista_().map(meta_);
  var url = ''; try { url = ScriptApp.getService().getUrl(); } catch (e) {}
  return ret_({ ok: true, usuarios: us, compart: cs, url: url });
}
function admSalvarUsuario(token, p) {
  var m = exigirMaster_(token); p = p || {};
  var login = String(p.login || '').trim().toLowerCase(), nome = limpa_(p.nome);
  if (!/^[a-z0-9._-]{3,30}$/.test(login)) throw new Error('Usuário: use de 3 a 30 letras minúsculas, números, ponto, hífen ou sublinhado.');
  if (nome.length < 3) throw new Error('Informe o nome da pessoa.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (achaLogin_(login)) throw new Error('Já existe um usuário com este nome de acesso.');
    var id = 'u' + Utilities.getUuid().slice(0, 8), ate = somaDias_(DIAS_PRIMEIRO_ACESSO);
    gravaUsuario_({ id: id, login: login, nome: nome, perfil: 'USUARIO', salt: '', hash: '', ativo: 'SIM', trocar: 'NAO', ver: '1', criado: agora_(), ultimo: '', liberaAte: ate });
    audit_(m.login, 'ADM_USUARIO_CRIADO', login);
    return { ok: true, id: id, login: login, liberaAte: ate };
  } finally { lock.releaseLock(); }
}
function admBloquearUsuario(token, id, bloquear) {
  var m = exigirMaster_(token), u = usuario_(id);
  if (!u) throw new Error('Usuário não encontrado.');
  if (u.perfil === 'MASTER') throw new Error('O usuário MASTER não pode ser bloqueado.');
  u.ativo = bloquear ? 'NAO' : 'SIM'; u.ver = String(Number(u.ver || 0) + 1); gravaUsuario_(u);
  audit_(m.login, bloquear ? 'ADM_USUARIO_BLOQUEADO' : 'ADM_USUARIO_LIBERADO', u.login); return { ok: true };
}
/** "Reabrir primeiro acesso": apaga a senha atual e libera a pessoa para criar uma nova (sem enviar senha nenhuma). */
function admRedefinirSenha(token, id) {
  var m = exigirMaster_(token), u = usuario_(id);
  if (!u) throw new Error('Usuário não encontrado.');
  if (u.perfil === 'MASTER') throw new Error('Para o MASTER, use o menu da planilha: Censo – Painel > Definir ou redefinir a senha do MASTER.');
  var ate = somaDias_(DIAS_PRIMEIRO_ACESSO);
  u.salt = ''; u.hash = ''; u.trocar = 'NAO'; u.liberaAte = ate; u.ver = String(Number(u.ver || 0) + 1); u.ativo = 'SIM';
  gravaUsuario_(u); audit_(m.login, 'ADM_ACESSO_REABERTO', u.login); return { ok: true, liberaAte: ate, login: u.login };
}
function admPublicar(token, p) {
  var m = exigirMaster_(token); p = p || {};
  var cfg = valCfg_(p.cfg), rows = valRows_(p.rows);
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var c = p.id ? compart_(p.id) : null;
    if (p.id && !c) throw new Error('Compartilhamento não encontrado.');
    var filtradas = filtra_(rows, cfg), res = resumo_(filtradas);
    if (!filtradas.length) throw new Error('Nenhum registro das escolas escolhidas. Confira a seleção de escolas.');
    var id = c ? c.id : 'c' + Utilities.getUuid().slice(0, 8), codigo = '';
    if (!c) c = { id: id, criadoPor: m.login, criadoEm: agora_(), status: 'ATIVO', codSal: '', codHash: '' };
    if (cfg.dest.tipo === 'codigo' && (!c.codHash || p.novoCodigo)) { codigo = codigo_(); c.codSal = Utilities.getUuid(); c.codHash = hashSenha_(codigo, c.codSal); }
    if (cfg.dest.tipo !== 'codigo') { c.codSal = ''; c.codHash = ''; }
    c.nome = cfg.nome; c.cfg = JSON.stringify(cfg); c.validade = cfg.validade || ''; c.atualizadoEm = agora_();
    c.nEscolas = String(res.escolas); c.nAlunos = String(res.alunos); c.nTurmas = String(res.turmas); c.nLinhas = String(filtradas.length);
    gravaSnap_(id, filtradas); gravaCompart_(c);
    audit_(m.login, p.id ? 'ADM_COMPART_ATUALIZADO' : 'ADM_COMPART_PUBLICADO', cfg.nome + ' (' + id + ') · ' + res.escolas + ' escolas, ' + res.alunos + ' alunos');
    return { ok: true, id: id, codigo: codigo, resumo: res };
  } finally { lock.releaseLock(); }
}
function admAtualizarDados(token, id, rows, app, config) {
  var m = exigirMaster_(token), c = compart_(id);
  if (!c) throw new Error('Compartilhamento não encontrado.');
  var cfg = cfgDe_(c); if (app) cfg.app = app; if (config) cfg.config = config;
  return admPublicar(token, { id: id, cfg: cfg, rows: rows });
}
function admPausar(token, id, pausar) {
  var m = exigirMaster_(token), c = compart_(id);
  if (!c) throw new Error('Compartilhamento não encontrado.');
  c.status = pausar ? 'PAUSADO' : 'ATIVO'; c.atualizadoEm = agora_(); gravaCompart_(c);
  audit_(m.login, pausar ? 'ADM_COMPART_PAUSADO' : 'ADM_COMPART_REATIVADO', c.nome); return { ok: true };
}
function admNovoCodigo(token, id) {
  var m = exigirMaster_(token), c = compart_(id);
  if (!c || cfgDe_(c).dest.tipo !== 'codigo') throw new Error('Este compartilhamento não usa código de acesso.');
  var codigo = codigo_(); c.codSal = Utilities.getUuid(); c.codHash = hashSenha_(codigo, c.codSal); c.atualizadoEm = agora_(); gravaCompart_(c);
  audit_(m.login, 'ADM_CODIGO_RENOVADO', c.nome); return { ok: true, codigo: codigo };
}
function admExcluirCompart(token, id) {
  var m = exigirMaster_(token), c = compart_(id);
  if (!c) throw new Error('Compartilhamento não encontrado.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = aba_(NOME.C, CAB.C); sh.deleteRow(c._l);
    var sn = ss_().getSheetByName(NOME.S + c.id); if (sn) ss_().deleteSheet(sn);
  } finally { lock.releaseLock(); }
  audit_(m.login, 'ADM_COMPART_EXCLUIDO', c.nome); return { ok: true };
}
function admAuditoria(token, limite) {
  exigirMaster_(token); limite = Math.min(Math.max(Number(limite) || 300, 10), 1000);
  var sh = aba_(NOME.A, CAB.A), n = sh.getLastRow(), ini = Math.max(2, n - limite + 1), out = [];
  if (n >= 2) out = sh.getRange(ini, 1, n - ini + 1, 4).getValues().reverse().map(function (r) { return { dataHora: txt_(r[0]), login: txt_(r[1]), evento: txt_(r[2]), detalhe: txt_(r[3]) }; });
  return ret_({ ok: true, eventos: out });
}

/* ====================== modo manutenção ====================== */
/** Pública (sem login): a tela de acesso e o painel perguntam se o sistema está em manutenção. Só devolve texto de aviso. */
function statusSistema(_token) { var s = statusPublico_(); s.versao = VERSAO; return s; }
function admManutencao(token) { exigirMaster_(token); return ret_({ ok: true, estado: manutEstado_() }); }
function admManutSalvar(token, p) {
  var m = exigirMaster_(token); p = p || {};
  var rx = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/, ant = manutCfg_();
  var c = {
    ativo: !!p.ativo,
    titulo: limpa_(p.titulo).slice(0, 80) || MANUT_PADRAO.titulo,
    mensagem: String(p.mensagem == null ? '' : p.mensagem).replace(/[<>`\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim().slice(0, 600) || MANUT_PADRAO.mensagem,
    previsao: String(p.previsao || '').trim(), contato: limpa_(p.contato).slice(0, 120),
    inicio: String(p.inicio || '').trim(), fim: String(p.fim || '').trim()
  };
  ['previsao', 'inicio', 'fim'].forEach(function (k) { if (c[k] && !rx.test(c[k])) throw new Error('Data e hora inválidas em "' + k + '".'); });
  if (c.inicio && !c.fim) throw new Error('Informe quando a manutenção programada termina.');
  if (c.fim && !c.inicio) throw new Error('Informe quando a manutenção programada começa.');
  if (c.inicio && c.fim <= c.inicio) throw new Error('O fim da manutenção deve ser depois do início.');
  c.por = m.login; c.em = agora_();
  PropertiesService.getScriptProperties().setProperty('MANUT', JSON.stringify(c));
  var det = c.ativo !== ant.ativo ? (c.ativo ? 'ATIVADA' : 'DESATIVADA') : 'AJUSTADA';
  audit_(m.login, 'ADM_MANUTENCAO', det + (c.inicio ? ' · agenda ' + c.inicio + ' a ' + c.fim : ''));
  return ret_({ ok: true, estado: manutEstado_() });
}
var MANUT_PADRAO = { ativo: false, titulo: 'Sistema em manutenção', mensagem: 'Estamos fazendo melhorias para você. Volte em alguns instantes.', previsao: '', contato: '', inicio: '', fim: '', por: '', em: '' };
function manutCfg_() {
  var c = {}, o = {}; try { c = JSON.parse(PropertiesService.getScriptProperties().getProperty('MANUT') || '{}'); } catch (e) {}
  for (var k in MANUT_PADRAO) o[k] = c[k] == null ? MANUT_PADRAO[k] : c[k];
  return o;
}
function agoraLocal_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm"); }
function manutEfetiva_(c) {
  c = c || manutCfg_(); if (c.ativo) return true;
  var ag = agoraLocal_(); return !!(c.inicio && ag >= c.inicio && (!c.fim || ag < c.fim));
}
function manutEstado_() { var c = manutCfg_(); return { cfg: c, efetiva: manutEfetiva_(c), agora: agoraLocal_() }; }
function statusPublico_() {
  var c = manutCfg_(), ef = manutEfetiva_(c), ag = agoraLocal_(), aviso = null;
  if (!ef && c.inicio && ag < c.inicio) aviso = { inicio: c.inicio, fim: c.fim };
  return { ok: true, manut: ef, titulo: c.titulo, mensagem: c.mensagem, previsao: ef ? (c.ativo ? c.previsao : c.fim) : '', contato: c.contato, aviso: aviso };
}

/* ====================== sessão e permissões ====================== */
function limpaTok_(t) { return String(t || '').replace(/[^A-Za-z0-9\-]/g, ''); }
function criaSessao_(s) { var t = Utilities.getUuid() + Utilities.getUuid(); guardaSessao_(t, s); return { token: t, s: s }; }
function guardaSessao_(t, s) { CacheService.getScriptCache().put('S_' + limpaTok_(t), JSON.stringify(s), SESSAO_SEG); }
function sessao_(token) {
  var j = CacheService.getScriptCache().get('S_' + limpaTok_(token));
  if (!j) throw new Error('Sessão expirada. Entre novamente.');
  var s = JSON.parse(j);
  if (s.uid) { var u = usuario_(s.uid); if (!u || u.ativo !== 'SIM' || String(u.ver) !== String(s.ver)) throw new Error('Sessão inválida. Entre novamente.'); s.perfil = u.perfil; }
  return s;
}
function semPend_(token) {
  var s = sessao_(token); if (s.pend) throw new Error('Troque a senha temporária para continuar.');
  if (s.perfil !== 'MASTER' && manutEfetiva_()) throw new Error('MANUTENCAO: O sistema está em manutenção.');
  return s;
}
function exigirMaster_(token) { var s = semPend_(token); if (s.perfil !== 'MASTER') throw new Error('Acesso restrito ao MASTER.'); return s; }
function podeVer_(s, c) {
  if (c.status !== 'ATIVO' || expirado_(c)) return false;
  var d = cfgDe_(c).dest || {};
  if (d.tipo === 'codigo') return s.perfil === 'CONVIDADO' && s.share === c.id;
  if (d.tipo === 'todos') return s.perfil === 'USUARIO';
  if (d.tipo === 'usuarios') return s.perfil === 'USUARIO' && (d.ids || []).indexOf(s.uid) >= 0;
  return false;
}
function meusCompart_(s) { return compartLista_().filter(function (c) { return podeVer_(s, c); }).map(metaPublica_); }

/* ====================== validação e transformação dos dados ====================== */
function limpa_(v) { return String(v == null ? '' : v).replace(/[<>"`\u0000-\u001f]/g, '').replace(/\s+/g, ' ').trim(); }
function valCfg_(c) {
  c = c || {};
  var nome = limpa_(c.nome).slice(0, 80); if (nome.length < 3) throw new Error('Dê um nome ao compartilhamento (mínimo 3 letras).');
  var abas = (c.abas || []).filter(function (a, i, v) { return ABAS_OK.indexOf(a) >= 0 && v.indexOf(a) === i; });
  if (!abas.length) throw new Error('Escolha ao menos um relatório para compartilhar.');
  var escolas = c.escolas === 'todas' ? 'todas' : (c.escolas || []).map(function (x) { return limpa_(x).slice(0, 20); }).filter(Boolean);
  if (escolas !== 'todas' && !escolas.length) throw new Error('Escolha ao menos uma escola ou marque "todas".');
  var perm = { imprimir: !!(c.perm && c.perm.imprimir), exportar: !!(c.perm && c.perm.exportar), marca: !(c.perm && c.perm.marca === false) };
  var d = c.dest || {}, tipo = ['usuarios', 'todos', 'codigo'].indexOf(d.tipo) >= 0 ? d.tipo : '', ids = [];
  if (!tipo) throw new Error('Escolha com quem compartilhar.');
  if (tipo === 'usuarios') {
    var ativos = {}; usuarios_().forEach(function (u) { if (u.ativo === 'SIM' && u.perfil === 'USUARIO') ativos[u.id] = 1; });
    ids = (d.ids || []).filter(function (i) { return ativos[i]; });
    if (!ids.length) throw new Error('Escolha ao menos um usuário cadastrado e ativo.');
  }
  var val = String(c.validade || '').trim();
  if (val && (!/^\d{4}-\d{2}-\d{2}$/.test(val) || val < hoje_())) throw new Error('A data de validade deve ser hoje ou uma data futura.');
  var app = {}; ['ano', 'mun', 'nof', 'prz', 'sig'].forEach(function (k) { app[k] = limpa_((c.app || {})[k]).slice(0, 120); });
  var config = null; if (c.config && typeof c.config === 'object') { config = c.config; if (JSON.stringify(config).length > 8000) throw new Error('Parâmetros muito grandes.'); }
  return { nome: nome, abas: abas, escolas: escolas, perm: perm, dest: { tipo: tipo, ids: ids }, validade: val, anonimizar: !!c.anonimizar, app: app, config: config };
}
function valRows_(rows) {
  if (!rows || !rows.length) throw new Error('Não há dados para publicar. Importe a planilha primeiro.');
  if (rows.length > MAX_LINHAS) throw new Error('Base grande demais (máximo ' + MAX_LINHAS + ' registros).');
  return rows.map(function (r) {
    if (!r || r.length !== 8) throw new Error('Formato de dados inválido.');
    return r.map(function (x) { return limpa_(x).slice(0, 200); });
  });
}
function filtra_(rows, cfg) {
  var set = {}; if (cfg.escolas !== 'todas') cfg.escolas.forEach(function (e) { set[e] = 1; });
  var out = rows.filter(function (r) { return cfg.escolas === 'todas' || set[r[0]]; });
  return cfg.anonimizar ? out.map(anon_) : out;
}
function anon_(r) {
  var n = String(r[3] || ''), ini = n.trim().split(/\s+/).filter(Boolean).map(function (p) { return p.charAt(0).toUpperCase() + '.'; }).join(' ');
  var x = r.slice(); x[3] = ini + ' [' + sha_(n.toUpperCase()).slice(0, 4) + ']';
  if (x[2]) x[2] = 'ID' + sha_('ia' + x[2]).slice(0, 10);
  return x;
}
function resumo_(rows) {
  var e = {}, a = {}, t = {};
  rows.forEach(function (r) { e[r[0]] = 1; a[r[2] || (r[3] + '|' + r[4])] = 1; if (r[5]) t[r[0] + '|' + r[5]] = 1; });
  return { escolas: Object.keys(e).length, alunos: Object.keys(a).length, turmas: Object.keys(t).length };
}

/* ====================== armazenamento (abas ocultas) ====================== */
function ss_() { return SpreadsheetApp.getActive(); }
function aba_(nome, cab) {
  var ss = ss_(), sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome); sh.getRange(1, 1, sh.getMaxRows(), Math.max(cab.length, 1)).setNumberFormat('@');
    sh.getRange(1, 1, 1, cab.length).setValues([cab]); sh.setFrozenRows(1); try { sh.hideSheet(); } catch (e) {}
  } else if (sh.getLastColumn() < cab.length) {
    sh.getRange(1, sh.getLastColumn() + 1, sh.getMaxRows(), cab.length - sh.getLastColumn()).setNumberFormat('@');
    sh.getRange(1, 1, 1, cab.length).setValues([cab]);
  }
  return sh;
}
/** Converte qualquer valor da planilha em texto (datas viram dd/MM/yyyy HH:mm:ss). */
function txt_(v) { if (v == null) return ''; if (v instanceof Date) return Utilities.formatDate(v, TZ, 'dd/MM/yyyy HH:mm:ss'); return String(v); }
/** O navegador só recebe dados simples: datas e valores vazios viram texto/ausentes. */
function ret_(o) { return JSON.parse(JSON.stringify(o)); }
function lerObjs_(sh, cab) {
  var v = sh.getDataRange().getValues(), o = [];
  for (var i = 1; i < v.length; i++) { if (!v[i][0]) continue; var x = { _l: i + 1 }; for (var j = 0; j < cab.length; j++) x[cab[j]] = txt_(v[i][j]); o.push(x); }
  return o;
}
function usuarios_() { return lerObjs_(aba_(NOME.U, CAB.U), CAB.U); }
function usuario_(id) { var l = usuarios_(); for (var i = 0; i < l.length; i++) if (l[i].id === id) return l[i]; return null; }
function achaLogin_(login) { var l = usuarios_(); for (var i = 0; i < l.length; i++) if (String(l[i].login).toLowerCase() === login) return l[i]; return null; }
function gravaUsuario_(u) { grava_(aba_(NOME.U, CAB.U), CAB.U, u); }
function compartLista_() { return lerObjs_(aba_(NOME.C, CAB.C), CAB.C); }
function compart_(id) { var l = compartLista_(); for (var i = 0; i < l.length; i++) if (l[i].id === id) return l[i]; return null; }
function gravaCompart_(c) { grava_(aba_(NOME.C, CAB.C), CAB.C, c); }
function grava_(sh, cab, o) {
  var row = cab.map(function (k) { return o[k] == null ? '' : String(o[k]); }), r = o._l || (sh.getLastRow() + 1);
  var rg = sh.getRange(r, 1, 1, row.length); rg.setNumberFormat('@'); rg.setValues([row]);
}
function gravaSnap_(id, rows) {
  var ss = ss_(), nome = NOME.S + id, sh = ss.getSheetByName(nome);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(nome);
  if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
  sh.getRange(1, 1, rows.length, 8).setNumberFormat('@');
  for (var i = 0; i < rows.length; i += 5000) { var part = rows.slice(i, i + 5000); sh.getRange(i + 1, 1, part.length, 8).setValues(part); }
  try { sh.hideSheet(); } catch (e) {}
}
function audit_(login, evento, detalhe) {
  try { var sh = aba_(NOME.A, CAB.A), rg = sh.getRange(sh.getLastRow() + 1, 1, 1, 4); rg.setNumberFormat('@'); rg.setValues([[agora_(), String(login || ''), evento, String(detalhe || '').slice(0, 300)]]); } catch (e) {}
}
function cfgDe_(c) { try { return JSON.parse(c.cfg || '{}'); } catch (e) { return {}; } }
function meta_(c) {
  var cfg = cfgDe_(c);
  return { id: c.id, nome: c.nome, abas: cfg.abas || [], perm: cfg.perm || {}, dest: cfg.dest || {}, escolas: cfg.escolas === 'todas' ? 'todas' : (cfg.escolas || []), validade: c.validade || '', status: c.status, expirado: expirado_(c), anonimizar: !!cfg.anonimizar, app: cfg.app || {}, config: cfg.config || null, nEscolas: +c.nEscolas || 0, nAlunos: +c.nAlunos || 0, nTurmas: +c.nTurmas || 0, criadoEm: c.criadoEm, atualizadoEm: c.atualizadoEm };
}
function metaPublica_(c) {
  var cfg = cfgDe_(c);
  return { id: c.id, nome: c.nome, abas: cfg.abas || [], perm: cfg.perm || {}, validade: c.validade || '', nEscolas: +c.nEscolas || 0, nAlunos: +c.nAlunos || 0, nTurmas: +c.nTurmas || 0, atualizadoEm: c.atualizadoEm };
}

/* ====================== utilitários ====================== */
function somaDias_(n) { return Utilities.formatDate(new Date(new Date().getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function agora_() { return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm:ss'); }
function hoje_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function expirado_(c) { return !!c.validade && String(c.validade) < hoje_(); }
function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join(''); }
function sha_(s) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)); }
function hashSenha_(senha, sal) { var h = sal + ':' + senha; for (var i = 0; i < ITER; i++) h = sha_(h + sal); return h; }
function codigo_() {
  var al = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', hx = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''), o = '';
  for (var i = 0; i < 8; i++) o += al.charAt(parseInt(hx.substr(i * 2, 2), 16) % al.length);
  return o;
}
