/**
 * Horas da Equipe — API do app (Google Apps Script + Google Sheets como banco de dados)
 *
 * Instalação (detalhes no README do repositório):
 *   1. Crie uma planilha nova e abra Extensões > Apps Script. Cole este arquivo inteiro.
 *   2. Escolha a função "setup" e clique em Executar. Autorize o acesso.
 *      Ela cria as abas, cadastra unidades e atendentes, liga o alerta diário das 7h
 *      e gera a senha do administrador (aparece no registro de execução e fica na aba Config).
 *   3. Implantar > Nova implantação > App da Web
 *      Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 *   4. Copie o endereço do App da Web (termina em /exec) para o arquivo config.js do site.
 *
 * Para atualizar sem perder nada do que já está na planilha:
 *   cole o código novo por cima, salve, rode "setup" uma vez (autorize se pedir) e depois
 *   Implantar > Gerenciar implantações > lápis > Versão: Nova versão > Implantar.
 *   O setup só acrescenta o que falta (abas, colunas, configurações); nunca apaga dados.
 */

var VERSAO = 2;

var ABAS = {
  Config: ['chave', 'valor', 'descricao'],
  Lojas: ['id', 'nome', 'capa', 'ordem', 'horario_seg', 'horario_ter', 'horario_qua', 'horario_qui', 'horario_sex', 'horario_sab', 'horario_dom'],
  Colaboradores: ['id', 'nome', 'loja', 'meta_semanal', 'foto', 'ordem'],
  Dias: ['data', 'colab_id', 'colaborador', 'loja', 'entrada', 'saida_almoco', 'volta_almoco', 'saida', 'folga', 'horas', 'atualizado_em', 'atualizado_por', 'ausencia', 'abono', 'cobre_loja', 'cobre_horario', 'obs'],
  Metas: ['colab_id', 'semana', 'meta'],
  Pagamentos: ['id', 'data', 'colab_id', 'colaborador', 'horas', 'tipo', 'obs', 'registrado_em'],
  Avisos: ['data_hora', 'colab_id', 'colaborador', 'loja', 'tipo', 'texto']
};

/* colunas que já existiam na primeira versão: as novas entram depois delas */
var LARGURA_V1 = { Lojas: 4, Dias: 12 };

var CONFIG_PADRAO = [
  ['senha_atendentes', '0450', 'Senha que os atendentes digitam para entrar'],
  ['senha_admin', '', 'Senha do administrador (gerada no setup; pode trocar aqui ou no app)'],
  ['atendentes_lancam', 'SIM', 'SIM: atendentes lançam e corrigem a semana atual e a anterior'],
  ['inicio_banco', '2026-11-27', 'Data a partir da qual o banco de horas conta (AAAA-MM-DD)'],
  ['dia_fechamento', '26', 'Dia em que o ciclo fecha: 26 = ciclo de 27 a 26; 0 = mês civil'],
  ['meta_padrao', '42:00', 'Meta semanal para novos colaboradores'],
  ['email_ativo', 'SIM', 'SIM: envia e-mail quando um atendente altera horários'],
  ['email_avisos', '', 'E-mail que recebe os avisos (vazio = dono da planilha)'],
  ['alerta_buracos', 'SIM', 'SIM: avisa por e-mail (às 7h e na hora) quando alguma unidade vai ficar sem ninguém'],
  ['capa', '', 'Imagem de capa da tela inicial (o app preenche)'],
  ['avisos_vistos', '0', 'Uso interno do app']
];

var EQUIPE_INICIAL = {
  lojas: [['802', 'Jacareí - Sala 802'], ['terreo', 'Jacareí - Loja térreo'], ['guararema', 'Guararema - Loja'], ['santa-branca', 'Santa Branca - Loja']],
  colabs: [
    ['yara', 'Yara', '802'], ['giovanna', 'Giovanna', '802'], ['felipe', 'Felipe', '802'], ['gabrielly', 'Gabrielly', '802'],
    ['laryssa', 'Laryssa', '802'], ['erika', 'Érika', '802'], ['poliana', 'Poliana', '802'],
    ['ana-clara', 'Ana Clara', 'terreo'], ['daniele', 'Daniele', 'terreo'],
    ['aline', 'Aline', 'guararema'], ['fernanda', 'Fernanda', 'guararema'],
    ['joyce', 'Joyce', 'santa-branca'], ['julio', 'Júlio', 'santa-branca']
  ]
};

/* horário de funcionamento (seg a dom) usado só na primeira vez; depois vale o que estiver na aba Lojas.
   Formato de cada dia: "08:00-18:00"; se fecha para almoço: "08:00-18:00/12:00-13:00"; vazio = fechada */
var HORARIOS_PADRAO = {
  '802': ['08:00-17:30', '08:00-17:30', '08:00-17:30', '08:00-17:30', '07:30-17:00', '', ''],
  'terreo': ['08:00-18:30', '08:00-18:30', '08:00-18:30', '08:00-18:30', '08:00-18:30', '09:00-13:00', ''],
  'guararema': ['09:00-18:00', '08:00-18:00', '08:00-18:00', '08:00-18:00', '08:00-18:00', '09:00-13:00', ''],
  'santa-branca': ['09:00-18:00', '08:00-18:00', '08:00-18:00', '08:00-18:00', '08:00-18:00', '09:00-13:00', '']
};
var DIAS_H = ['horario_seg', 'horario_ter', 'horario_qua', 'horario_qui', 'horario_sex', 'horario_sab', 'horario_dom'];

/* ausências: falta desconta do banco; atestado, férias e licença abonam o dia; "a confirmar" espera o administrador */
var AUSENCIAS = { falta: 'Falta', atestado: 'Atestado', ferias: 'Férias', licenca: 'Licença', avisada: 'A confirmar' };
var MOTIVOS = ['Consulta ou atestado médico', 'Imprevisto pessoal', 'Outro motivo'];
var MIN_BURACO = 5;

var DS = ['Dom', 'Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb'];
var _cfg = null, _memo = {};

/* ===================== instalação e atualização ===================== */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  _cfg = null; _memo = {};
  try { ss.setSpreadsheetTimeZone('America/Sao_Paulo'); } catch (e) {}
  var antiga = props.getProperty('ESTRUTURA') !== String(VERSAO);
  estrutura_(ss);
  ['Página1', 'Planilha1', 'Sheet1'].forEach(function (n) {
    var p = ss.getSheetByName(n);
    if (p && p.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(p);
  });
  if (!props.getProperty('SEGREDO')) props.setProperty('SEGREDO', Utilities.getUuid() + Utilities.getUuid());

  var existe = {}, v = aba_('Config').getDataRange().getValues();
  for (var i = 1; i < v.length; i++) existe[String(v[i][0]).trim()] = true;
  var novos = CONFIG_PADRAO.filter(function (p) { return !existe[p[0]]; }).map(function (p) { return p.slice(); });
  novos.forEach(function (p) { if (p[0] === 'senha_admin') p[1] = String(Math.floor(100000 + Math.random() * 900000)); });
  if (novos.length) escreverNovas_(aba_('Config'), novos);

  if (aba_('Lojas').getLastRow() < 2) {
    escreverNovas_(aba_('Lojas'), EQUIPE_INICIAL.lojas.map(function (l, i) { return [l[0], l[1], '', String(i)].concat(HORARIOS_PADRAO[l[0]] || vazio7_()); }));
  } else if (antiga) {
    horariosPadrao_();
  }
  if (aba_('Colaboradores').getLastRow() < 2) {
    var ordem = {};
    escreverNovas_(aba_('Colaboradores'), EQUIPE_INICIAL.colabs.map(function (c) {
      ordem[c[2]] = ordem[c[2]] || 0;
      return [c[0], c[1], c[2], '42:00', '', String(ordem[c[2]]++)];
    }));
  }
  props.setProperty('ESTRUTURA', String(VERSAO));
  var alerta = gatilho_();
  _cfg = null; _memo = {};
  var msg = 'Pronto! Nada do que já estava na planilha foi apagado. Senha do administrador: ' + cfg_().senha_admin + ' (está na aba Config; pode trocar). ' +
    (alerta ? 'Alerta diário das 7h ligado. ' : 'Não consegui ligar o alerta diário das 7h: rode o setup de novo e autorize. ') +
    'Para publicar: Implantar > Gerenciar implantações > lápis > Nova versão (ou Nova implantação, se for a primeira vez).';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}

/* cria as abas que faltam e acrescenta os cabeçalhos novos no fim; recusa se uma coluna nova já tiver outro conteúdo */
function estrutura_(ss) {
  var conflitos = [];
  Object.keys(LARGURA_V1).forEach(function (nome) {
    var sh = ss.getSheetByName(nome);
    if (!sh) return;
    var cab = ABAS[nome], ini = LARGURA_V1[nome], n = cab.length - ini, max = sh.getMaxColumns();
    if (max <= ini) return;
    var w = Math.min(n, max - ini), linhas = Math.max(sh.getLastRow(), 1);
    var v = sh.getRange(1, ini + 1, linhas, w).getValues();
    for (var j = 0; j < w; j++) {
      var h = String(v[0][j] === null || v[0][j] === undefined ? '' : v[0][j]).trim();
      if (h && h !== cab[ini + j]) { conflitos.push(nome + ', coluna ' + coluna_(ini + j) + ' (“' + h + '”)'); continue; }
      if (!h) {
        for (var i = 1; i < v.length; i++) {
          if (String(v[i][j] === null || v[i][j] === undefined ? '' : v[i][j]).trim()) { conflitos.push(nome + ', coluna ' + coluna_(ini + j) + ' (tem dados sem título)'); break; }
        }
      }
    }
  });
  if (conflitos.length) {
    throw erro_('setup', 'Nada foi alterado: estas colunas já têm outro conteúdo e o app precisa delas: ' + conflitos.join('; ') +
      '. Mova esse conteúdo para colunas mais à direita e rode o setup de novo.');
  }
  Object.keys(ABAS).forEach(function (nome) {
    var sh = ss.getSheetByName(nome) || ss.insertSheet(nome), cab = ABAS[nome];
    if (sh.getMaxColumns() < cab.length) sh.insertColumnsAfter(sh.getMaxColumns(), cab.length - sh.getMaxColumns());
    sh.getRange(1, 1, Math.max(sh.getMaxRows(), 2), cab.length).setNumberFormat('@');
    var atual = sh.getRange(1, 1, 1, cab.length).getValues()[0];
    if (atual.join('') === '') {
      sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
      sh.setFrozenRows(1);
      return;
    }
    for (var j = 0; j < cab.length; j++) {
      if (String(atual[j] === null || atual[j] === undefined ? '' : atual[j]).trim() === '') sh.getRange(1, j + 1).setValue(cab[j]).setFontWeight('bold');
    }
  });
}

/* preenche o horário de funcionamento das unidades conhecidas que ainda não têm nenhum */
function horariosPadrao_() {
  var sh = aba_('Lojas'), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    var p = HORARIOS_PADRAO[String(v[i][0] || '').trim()];
    if (!p) continue;
    var vazio = true;
    for (var j = 4; j < 11; j++) if (String(v[i][j] === null || v[i][j] === undefined ? '' : v[i][j]).trim()) vazio = false;
    if (vazio) sh.getRange(i + 1, 5, 1, 7).setNumberFormat('@').setValues([p]);
  }
  _memo.lojas = null;
}

/* chamada no começo de cada pedido: se o código foi atualizado e o setup não rodou, ajusta a planilha uma vez */
function migrar_() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('ESTRUTURA') === String(VERSAO)) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName('Config')) return;
  var lock = trava_();
  try {
    if (p.getProperty('ESTRUTURA') === String(VERSAO)) return;
    estrutura_(ss);
    horariosPadrao_();
    p.setProperty('ESTRUTURA', String(VERSAO));
  } finally { lock.releaseLock(); }
}

function gatilho_() {
  try {
    var tem = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'alertaDiario'; });
    if (!tem) ScriptApp.newTrigger('alertaDiario').timeBased().atHour(7).everyDays(1).inTimezone('America/Sao_Paulo').create();
    return true;
  } catch (e) {
    Logger.log('Alerta diário não ligado: ' + e);
    return false;
  }
}

function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('Horas da Equipe')
      .addItem('Configurar / mostrar senha do admin', 'setup')
      .addToUi();
  } catch (e) {}
}

/* ===================== entrada HTTP ===================== */

function doGet() {
  return json_({ ok: true, app: 'horas-da-equipe', versao: VERSAO });
}

function doPost(e) {
  var out;
  try {
    _cfg = null; _memo = {};
    migrar_();
    var r = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = rotear_(r);
  } catch (err) {
    out = { ok: false, code: (err && err.code) || 'erro', erro: (err && err.message) || String(err) };
  }
  return json_(out);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function rotear_(r) {
  var a = String(r.a || '');
  var publico = { inicio: acaoInicio_, entrar: acaoEntrar_, admin: acaoAdmin_ };
  if (publico[a]) return ok_(publico[a](r));
  var s = sessao_(r.t);
  if (a === 'meus' || a === 'ausencia') {
    if (s.r !== 'c') throw erro_('permissao', 'Sem permissão');
    return ok_(a === 'meus' ? acaoMeus_(s) : acaoAusencia_(s, r));
  }
  if (a === 'salvar') return ok_(acaoSalvar_(s, r));
  if (s.r !== 'a') throw erro_('permissao', 'Sem permissão');
  var adm = { tudo: acaoTudo_, meta: acaoMeta_, pago: acaoPago_, colab: acaoColab_, lojas: acaoLojas_, config: acaoConfig_, imagem: acaoImagem_, visto: acaoVisto_ };
  if (!adm[a]) throw erro_('acao', 'Ação desconhecida');
  return ok_(adm[a](r));
}

function ok_(o) { o = o || {}; o.ok = true; return o; }
function erro_(code, msg) { var e = new Error(msg); e.code = code; return e; }

/* ===================== ações públicas ===================== */

function acaoInicio_() {
  return {
    versao: VERSAO,
    capa: url_(cfg_().capa),
    fech: fech_(),
    lojas: lojas_().map(pubLoja_),
    colabs: colabs_().map(function (c) { return { id: c.id, nome: c.nome, loja: c.loja, foto: c.foto, ordem: c.ordem }; })
  };
}

function acaoEntrar_(r) {
  var c = colab_(r.colab);
  if (!c) throw erro_('colab', 'Atendente não encontrado');
  var chave = 'c_' + c.id;
  travado_(chave);
  var cf = cfg_();
  if (String(r.pin || '') !== String(cf.senha_atendentes)) { falhou_(chave); throw erro_('senha', 'Senha incorreta'); }
  liberou_(chave);
  aviso_(c, 'acesso', 'entrou no app');
  return { t: assinar_({ r: 'c', id: c.id, exp: Date.now() + 30 * 864e5, h: hashCurto_(cf.senha_atendentes) }), colab: pubColab_(c) };
}

function acaoAdmin_(r) {
  travado_('admin');
  var cf = cfg_();
  if (!cf.senha_admin || String(r.senha || '') !== String(cf.senha_admin)) { falhou_('admin'); throw erro_('senha', 'Senha incorreta'); }
  liberou_('admin');
  return { t: assinar_({ r: 'a', exp: Date.now() + 30 * 864e5, h: hashCurto_(cf.senha_admin) }) };
}

/* ===================== ações de quem está logado ===================== */

function acaoMeus_(s) {
  var c = colab_(s.id);
  return { versao: VERSAO, cfg: pubCfg_(), colab: pubColab_(c), lojas: lojas_().map(pubLoja_), dias: dias_(c.id, true), metas: metas_(c.id), pagos: pagos_(c.id) };
}

function acaoTudo_() {
  var cf = cfg_(), p = pubCfg_();
  p.senha = String(cf.senha_atendentes);
  p.emailAtivo = sim_(cf.email_ativo);
  p.email = String(cf.email_avisos || '');
  p.alerta = sim_(cf.alerta_buracos);
  p.visto = String(cf.avisos_vistos || '0');
  return { versao: VERSAO, cfg: p, lojas: lojas_().map(pubLoja_), colabs: colabs_().map(pubColab_), dias: dias_(''), metas: metas_(''), pagos: pagos_(''), avisos: avisos_(200) };
}

/* salva dias de um colaborador. O atendente só mexe nos horários; folga, ausência, abono,
   cobertura e observação são do administrador (ficam como estavam quando o atendente salva) */
function acaoSalvar_(s, r) {
  var adm = s.r === 'a', cf = cfg_();
  var cid = adm ? String(r.colab || '') : s.id, c = colab_(cid);
  if (!c) throw erro_('colab', 'Atendente não encontrado');
  if (!adm && !sim_(cf.atendentes_lancam)) throw erro_('permissao', 'Os horários são lançados pelo administrador');
  var ids = idsLojas_();
  var dias = (r.dias || []).slice(0, adm ? 62 : 14).map(function (d) {
    var o = { data: data_(d.data), e: hora_(d.e), so: hora_(d.so), vo: hora_(d.vo), s: hora_(d.s), folga: !!d.folga };
    if (adm) {
      if ('aus' in d) o.aus = aus_(d.aus);
      if ('ab' in d) { var ab = Math.round(Number(d.ab)); o.ab = ab > 0 && ab <= 1440 ? ab : 0; }
      if ('cl' in d) o.cl = ids[String(d.cl || '')] && String(d.cl) !== c.loja ? String(d.cl) : '';
      if ('ch' in d) o.ch = faixaTxt_(d.ch);
      if ('obs' in d) o.obs = String(d.obs || '').replace(/\s+/g, ' ').trim().slice(0, 120);
    }
    return o;
  }).filter(function (d) { return d.data; });
  if (!adm) {
    var sem = segunda_(hoje_()), de = addDias_(sem, -7), ate = addDias_(sem, 6);
    if (dias.some(function (d) { return d.data < de || d.data > ate; })) throw erro_('permissao', 'Só dá para alterar a semana atual e a anterior');
  }
  var lock = trava_();
  try {
    var sh = aba_('Dias'), v = sh.getDataRange().getValues(), idx = {};
    for (var i = 1; i < v.length; i++) idx[data_(v[i][0]) + '|' + String(v[i][1])] = i + 1;
    var muds = [], novas = [];
    dias.forEach(function (d) {
      var linha = idx[d.data + '|' + cid], a = linha ? reg_(v[linha - 1]) : null;
      var b = {
        e: d.e, so: d.so, vo: d.vo, s: d.s,
        folga: adm ? d.folga : (a ? a.folga : false),
        aus: 'aus' in d ? d.aus : (a ? a.aus : ''),
        ab: 'ab' in d ? d.ab : (a ? a.ab : 0),
        cl: 'cl' in d ? d.cl : (a ? a.cl : ''),
        ch: 'ch' in d ? d.ch : (a ? a.ch : ''),
        obs: 'obs' in d ? d.obs : (a ? a.obs : '')
      };
      normaliza_(b);
      if (a && chave_(a) === chave_(b)) return;
      if (!a && vazio_(b)) return;
      var row = linhaDia_(d.data, c, b, adm ? 'admin' : c.nome);
      if (linha) sh.getRange(linha, 1, 1, row.length).setNumberFormat('@').setValues([row]);
      else novas.push(row);
      muds.push({ data: d.data, antes: a ? [a.e, a.so, a.vo, a.s, a.folga] : null, depois: [b.e, b.so, b.vo, b.s, b.folga], b: b });
    });
    if (novas.length) escreverNovas_(sh, novas);
    var alerta = '';
    if (!adm && muds.length) {
      alerta = alertaMudanca_(v, c.id, muds);
      var txt = resumo_(muds) + alerta;
      avisoSemTrava_(c, 'horas', txt);
      emailHoras_(c, txt, !!alerta);
    }
    return { salvos: muds.length, buraco: !!alerta };
  } finally {
    lock.releaseLock();
  }
}

/* o atendente avisa que vai faltar (ou cancela o aviso); o dia fica "a confirmar" até o administrador classificar */
function acaoAusencia_(s, r) {
  var c = colab_(s.id);
  if (!c) throw erro_('colab', 'Atendente não encontrado');
  var de = data_(r.de), ate = data_(r.ate) || de;
  if (!de) throw erro_('data', 'Escolha o dia');
  if (ate < de) { var t = de; de = ate; ate = t; }
  var hoje = hoje_(), min = addDias_(segunda_(hoje), -7), max = addDias_(hoje, 60);
  if (de < min || ate > max) throw erro_('data', 'Escolha um dia entre a semana passada e os próximos 60 dias');
  var datas = [];
  for (var d = de; d <= ate; d = addDias_(d, 1)) {
    datas.push(d);
    if (datas.length > 31) throw erro_('data', 'Avise no máximo 31 dias de uma vez');
  }
  var cancelar = !!r.cancelar;
  var motivo = MOTIVOS.indexOf(String(r.motivo)) >= 0 ? String(r.motivo) : MOTIVOS[2];
  var det = String(r.txt || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  var lock = trava_();
  try {
    var sh = aba_('Dias'), v = sh.getDataRange().getValues(), idx = {};
    for (var i = 1; i < v.length; i++) idx[data_(v[i][0]) + '|' + String(v[i][1])] = i + 1;
    var feitos = [], novas = [], muds = [];
    datas.forEach(function (dia) {
      var linha = idx[dia + '|' + c.id], a = linha ? reg_(v[linha - 1]) : null, b;
      if (cancelar) {
        if (!a || a.aus !== 'avisada') return;
        b = copia_(a);
        b.aus = '';
        if (/^Aviso do atendente/.test(b.obs)) b.obs = '';
      } else {
        if (a && (a.folga || a.aus)) return;
        b = a ? copia_(a) : { e: '', so: '', vo: '', s: '', folga: false, aus: '', ab: 0, cl: '', ch: '', obs: '' };
        b.aus = 'avisada';
        b.obs = ('Aviso do atendente: ' + motivo + (det ? ' — ' + det : '')).slice(0, 120);
      }
      normaliza_(b);
      var row = linhaDia_(dia, c, b, c.nome);
      if (linha) sh.getRange(linha, 1, 1, row.length).setNumberFormat('@').setValues([row]);
      else novas.push(row);
      feitos.push(dia);
      muds.push({ data: dia, b: b });
    });
    if (novas.length) escreverNovas_(sh, novas);
    if (!feitos.length) return { dias: 0 };
    var alerta = cancelar ? '' : alertaMudanca_(v, c.id, muds);
    var periodo = feitos.length === 1 ? rotulo_(feitos[0]) : rotulo_(feitos[0]) + ' a ' + rotulo_(feitos[feitos.length - 1]) + ' (' + feitos.length + ' dias)';
    var txt = (cancelar ? 'cancelou o aviso de ausência: ' + periodo : 'avisou ausência: ' + periodo + ' · ' + motivo + (det ? ' (' + det + ')' : '')) + alerta;
    avisoSemTrava_(c, 'ausencia', txt);
    emailAusencia_(c, txt, !!alerta, cancelar);
    return { dias: feitos.length, buraco: !!alerta };
  } finally {
    lock.releaseLock();
  }
}

/* ===================== ações do administrador ===================== */

function acaoMeta_(r) {
  var c = colab_(r.colab);
  if (!c) throw erro_('colab', 'Atendente não encontrado');
  var sem = segunda_(data_(r.semana) || hoje_()), m = Number(r.meta);
  if (!(m >= 0 && m <= 10080)) throw erro_('meta', 'Meta inválida');
  var lock = trava_();
  try {
    var sh = aba_('Metas'), ex = linhas_('Metas').filter(function (x) { return String(x.colab_id) === c.id && data_(x.semana) === sem; })[0];
    var row = [c.id, sem, hhmm_(m)];
    if (ex) sh.getRange(ex._l, 1, 1, 3).setNumberFormat('@').setValues([row]);
    else escreverNovas_(sh, [row]);
  } finally { lock.releaseLock(); }
  return {};
}

function acaoPago_(r) {
  var lock = trava_();
  try {
    var sh = aba_('Pagamentos');
    if (r.op === 'del') {
      var p = linhas_('Pagamentos').filter(function (x) { return String(x.id) === String(r.id); })[0];
      if (p) sh.deleteRow(p._l);
      return {};
    }
    var c = colab_(r.colab);
    if (!c) throw erro_('colab', 'Atendente não encontrado');
    var min = Number(r.min);
    if (!(min > 0 && min <= 10080)) throw erro_('horas', 'Horas inválidas');
    var id = /^[A-Za-z0-9_-]{4,40}$/.test(String(r.id || '')) ? String(r.id) : 'p' + Utilities.getUuid().slice(0, 8);
    escreverNovas_(sh, [[id, data_(r.data) || hoje_(), c.id, c.nome, hhmm_(min), r.tipo === 'folga' ? 'Compensadas com folga' : 'Pagas em folha', String(r.obs || '').slice(0, 80), agora_()]]);
    return { id: id };
  } finally { lock.releaseLock(); }
}

function acaoColab_(r) {
  var lock = trava_();
  try {
    var sh = aba_('Colaboradores'), lista = colabs_(), x = r.colab || {}, id = String(x.id || '');
    var ex = lista.filter(function (c) { return c.id === id; })[0];
    if (r.op === 'del') { if (ex) sh.deleteRow(ex._l); _memo.colabs = null; return {}; }
    var nome = String(x.nome || '').trim().replace(/\s+/g, ' ').slice(0, 40);
    if (!nome) throw erro_('nome', 'Digite o nome');
    var loja = String(x.loja || '');
    if (!lojas_().some(function (l) { return l.id === loja; })) throw erro_('loja', 'Unidade inválida');
    if (!ex && !/^[A-Za-z0-9_-]{1,40}$/.test(id)) id = slug_(nome) + '-' + Utilities.getUuid().slice(0, 4);
    var meta = Number(x.meta);
    if (!(meta >= 0 && meta <= 10080)) meta = minutos_(cfg_().meta_padrao) || 2520;
    var foto = x.foto !== undefined ? url_(x.foto) : (ex ? ex.foto : '');
    var ordem = x.ordem !== undefined ? (Number(x.ordem) || 0) : (ex && ex.loja === loja ? ex.ordem : lista.filter(function (c) { return c.loja === loja; }).length);
    var row = [id, nome, loja, hhmm_(meta), foto, String(ordem)];
    if (ex) sh.getRange(ex._l, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    else escreverNovas_(sh, [row]);
    _memo.colabs = null;
    return { colab: { id: id, nome: nome, loja: loja, meta: meta, foto: foto, ordem: ordem } };
  } finally { lock.releaseLock(); }
}

function acaoLojas_(r) {
  var atuais = {};
  lojas_().forEach(function (l) { atuais[l.id] = l; });
  var lista = (r.lojas || []).map(function (l, i) {
    var nome = String(l.nome || '').trim().replace(/\s+/g, ' ').slice(0, 60);
    var id = /^[A-Za-z0-9_-]{1,40}$/.test(String(l.id || '')) ? String(l.id) : slug_(nome) + '-' + Utilities.getUuid().slice(0, 4);
    var h = Array.isArray(l.h) && l.h.length === 7 ? l.h.map(horarioTxt_) : (atuais[id] ? atuais[id].h.slice() : vazio7_());
    return [id, nome, url_(l.capa), String(i)].concat(h);
  }).filter(function (l) { return l[1]; });
  var ids = lista.map(function (l) { return l[0]; });
  var orfa = colabs_().filter(function (c) { return ids.indexOf(c.loja) < 0; })[0];
  if (orfa) throw erro_('loja', 'Mova ou exclua os atendentes da unidade antes de excluí-la (' + orfa.nome + ')');
  var lock = trava_();
  try {
    var sh = aba_('Lojas'), n = sh.getLastRow(), w = ABAS.Lojas.length;
    if (n > 1) sh.getRange(2, 1, n - 1, w).clearContent();
    if (lista.length) sh.getRange(2, 1, lista.length, w).setNumberFormat('@').setValues(lista);
  } finally { lock.releaseLock(); }
  _memo.lojas = null;
  return { lojas: lojas_().map(pubLoja_) };
}

function acaoConfig_(r) {
  var p = r.patch || {}, novo = {}, out = {};
  if ('senha' in p) {
    if (!/^\d{3,12}$/.test(String(p.senha))) throw erro_('senha', 'A senha dos atendentes deve ter de 3 a 12 números');
    novo.senha_atendentes = String(p.senha);
  }
  if ('senhaAdmin' in p) {
    if (String(p.senhaAdmin).length < 6) throw erro_('senha', 'A senha do admin precisa de pelo menos 6 caracteres');
    novo.senha_admin = String(p.senhaAdmin);
  }
  if ('lancam' in p) novo.atendentes_lancam = p.lancam ? 'SIM' : 'NÃO';
  if ('inicio' in p) {
    var d = data_(p.inicio);
    if (!d) throw erro_('data', 'Data inválida');
    novo.inicio_banco = d;
  }
  if ('fech' in p) {
    var f = parseInt(p.fech, 10);
    if (isNaN(f) || f < 0 || f > 27) throw erro_('ciclo', 'O dia de fechamento vai de 0 a 27');
    novo.dia_fechamento = String(f);
  }
  if ('metaPadrao' in p) {
    var m = Number(p.metaPadrao);
    if (!(m >= 0 && m <= 10080)) throw erro_('meta', 'Meta inválida');
    novo.meta_padrao = hhmm_(m);
  }
  if ('emailAtivo' in p) novo.email_ativo = p.emailAtivo ? 'SIM' : 'NÃO';
  if ('alerta' in p) novo.alerta_buracos = p.alerta ? 'SIM' : 'NÃO';
  if ('email' in p) {
    var em = String(p.email || '').trim();
    if (em && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) throw erro_('email', 'E-mail inválido');
    novo.email_avisos = em;
  }
  var lock = trava_();
  try { setCfg_(novo); } finally { lock.releaseLock(); }
  if (novo.senha_admin) out.t = assinar_({ r: 'a', exp: Date.now() + 30 * 864e5, h: hashCurto_(novo.senha_admin) });
  return out;
}

function acaoImagem_(r) {
  var alvo = String(r.alvo || ''), sh = null, linha = 0, col = 0, antigo = '';
  if (alvo === 'capa') {
    antigo = cfg_().capa;
  } else if (alvo.indexOf('loja:') === 0) {
    var l = linhas_('Lojas').filter(function (x) { return String(x.id) === alvo.slice(5); })[0];
    if (!l) throw erro_('loja', 'Unidade não encontrada');
    sh = aba_('Lojas'); linha = l._l; col = 3; antigo = String(l.capa || '');
  } else if (alvo.indexOf('colab:') === 0) {
    var c = colab_(alvo.slice(6));
    if (!c) throw erro_('colab', 'Atendente não encontrado');
    sh = aba_('Colaboradores'); linha = c._l; col = 5; antigo = c.foto;
  } else {
    throw erro_('imagem', 'Destino inválido');
  }
  var url = '';
  if (!r.remover) {
    var dados = String(r.dados || '');
    if (!dados) throw erro_('imagem', 'Imagem vazia');
    if (dados.length > 8000000) throw erro_('imagem', 'Imagem grande demais');
    var tipo = /^image\/(jpeg|png|webp)$/.test(String(r.tipo)) ? String(r.tipo) : 'image/jpeg';
    var file = pasta_().createFile(Utilities.newBlob(Utilities.base64Decode(dados), tipo, 'imagem-' + Date.now() + '.jpg'));
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
    catch (e) { file.setTrashed(true); throw erro_('imagem', 'O Google Drive não deixou compartilhar a imagem por link'); }
    url = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1600';
  }
  var lock = trava_();
  try {
    if (alvo === 'capa') setCfg_({ capa: url });
    else sh.getRange(linha, col).setNumberFormat('@').setValue(url);
  } finally { lock.releaseLock(); }
  _memo = {};
  apagarImagem_(antigo);
  return { url: url };
}

function acaoVisto_() {
  var agora = agora_(), lock = trava_();
  try { setCfg_({ avisos_vistos: agora }); } finally { lock.releaseLock(); }
  return { visto: agora };
}

/* ===================== escala: quem está em cada unidade e os momentos sem ninguém ===================== */

/* trechos trabalhados no dia, em minutos (mesma regra do app: horário menor que o anterior vira o dia) */
function segmentos_(r) {
  var prev = null, add = 0;
  var t = [r.e, r.so, r.vo, r.s].map(function (x) {
    var h = hora_(x);
    if (!h) return null;
    var v = Number(h.slice(0, 2)) * 60 + Number(h.slice(3)) + add;
    if (prev !== null && v < prev) { add += 1440; v += 1440; }
    prev = v;
    return v;
  });
  var p = t.filter(function (v) { return v !== null; });
  if (!p.length || t[0] === null || p[p.length - 1] - p[0] >= 1440) return [];
  if (t[1] === null && t[2] === null) return t[3] === null ? [] : [[t[0], t[3]]];
  if (t[2] === null) return [[t[0], t[1]]];
  if (t[1] === null) return [];
  return t[3] === null ? [[t[0], t[1]]] : [[t[0], t[1]], [t[2], t[3]]];
}

/* onde a pessoa está em cada trecho do dia: na própria unidade ou na que está cobrindo */
function partes_(r, casa, ids) {
  if (!r || r.folga || r.aus) return [];
  var segs = segmentos_(r), cob = r.cl && ids[r.cl] && r.cl !== casa ? r.cl : '';
  if (!cob) return segs.map(function (g) { return { l: casa, a: g[0], b: g[1] }; });
  var j = faixa_(r.ch);
  if (!j) return segs.map(function (g) { return { l: cob, a: g[0], b: g[1] }; });
  var out = [];
  segs.forEach(function (g) {
    var ia = Math.max(g[0], j[0]), ib = Math.min(g[1], j[1]);
    if (ia >= ib) { out.push({ l: casa, a: g[0], b: g[1] }); return; }
    if (g[0] < ia) out.push({ l: casa, a: g[0], b: ia });
    out.push({ l: cob, a: ia, b: ib });
    if (ib < g[1]) out.push({ l: casa, a: ib, b: g[1] });
  });
  return out;
}

/* pedaços do horário de funcionamento sem ninguém (ignora buracos de menos de 5 minutos) */
function faltas_(f, segs) {
  var s = segs.map(function (g) { return [Math.max(g[0], f[0]), Math.min(g[1], f[1])]; })
    .filter(function (g) { return g[1] > g[0]; }).sort(function (a, b) { return a[0] - b[0]; });
  var out = [], cur = f[0];
  s.forEach(function (g) { if (g[0] > cur) out.push([cur, g[0]]); cur = Math.max(cur, g[1]); });
  if (cur < f[1]) out.push([cur, f[1]]);
  return out.filter(function (g) { return g[1] - g[0] >= MIN_BURACO; });
}

function temDado_(r) { return !!(r && (r.folga || r.aus || r.ab || r.e || r.so || r.vo || r.s)); }

/* a escala da unidade conta como lançada na semana se alguém dela (ou alguém cobrindo) tem algo lançado */
function lancada_(l, iso, mapa, cs) {
  var seg = segunda_(iso);
  for (var k = 0; k < 7; k++) {
    var dia = mapa[addDias_(seg, k)];
    if (!dia) continue;
    for (var i = 0; i < cs.length; i++) {
      var r = dia[cs[i].id];
      if (r && (cs[i].loja === l.id ? temDado_(r) : r.cl === l.id)) return true;
    }
  }
  return false;
}

function mapaDias_(v) {
  var m = {};
  for (var i = 1; i < v.length; i++) {
    var iso = data_(v[i][0]), cid = String(v[i][1] || '');
    if (!iso || !cid) continue;
    (m[iso] = m[iso] || {})[cid] = reg_(v[i]);
  }
  return m;
}

function buracosDatas_(datas, mapa) {
  var ls = lojas_(), cs = colabs_(), ids = idsLojas_(), out = [];
  datas.forEach(function (iso) {
    ls.forEach(function (l) {
      var js = janelas_(l.h[(diaSemana_(iso) + 6) % 7]);
      if (!js.length || !lancada_(l, iso, mapa, cs)) return;
      var dia = mapa[iso] || {}, segs = [], g = [];
      cs.forEach(function (c) {
        partes_(dia[c.id], c.loja, ids).forEach(function (p) { if (p.l === l.id) segs.push([p.a, p.b]); });
      });
      js.forEach(function (f) { g = g.concat(faltas_(f, segs)); });
      if (g.length) out.push({ loja: l, data: iso, faltas: g });
    });
  });
  return out;
}

/* compara a escala antes e depois de uma mudança do atendente e descreve os buracos novos (de hoje em diante) */
function alertaMudanca_(v, cid, muds) {
  var hoje = hoje_(), datas = muds.map(function (m) { return m.data; }).filter(function (d) { return d >= hoje; });
  if (!datas.length) return '';
  var antes = mapaDias_(v), depois = {};
  Object.keys(antes).forEach(function (k) { depois[k] = antes[k]; });
  muds.forEach(function (m) {
    var dia = {};
    Object.keys(depois[m.data] || {}).forEach(function (k) { dia[k] = depois[m.data][k]; });
    dia[cid] = m.b;
    depois[m.data] = dia;
  });
  var total = function (lista) {
    var o = {};
    lista.forEach(function (x) { o[x.loja.id + '|' + x.data] = x.faltas.reduce(function (s, g) { return s + g[1] - g[0]; }, 0); });
    return o;
  };
  var a = total(buracosDatas_(datas, antes));
  var novos = buracosDatas_(datas, depois).filter(function (x) {
    var k = x.loja.id + '|' + x.data;
    return x.faltas.reduce(function (s, g) { return s + g[1] - g[0]; }, 0) > (a[k] || 0);
  });
  if (!novos.length) return '';
  var porLoja = {}, ordem = [];
  novos.forEach(function (x) {
    if (!porLoja[x.loja.id]) { porLoja[x.loja.id] = { nome: x.loja.nome, itens: [] }; ordem.push(x.loja.id); }
    porLoja[x.loja.id].itens.push(rotulo_(x.data) + ' ' + faixasTxt_(x.faltas));
  });
  return ' · Atenção: ' + ordem.map(function (k) {
    var o = porLoja[k], it = o.itens, resto = it.length - 3;
    return o.nome + ' fica sem ninguém ' + (resto > 0 ? it.slice(0, 3).join('; ') + ' e em mais ' + resto + (resto > 1 ? ' dias' : ' dia') : it.join('; '));
  }).join(' · ');
}

function faixasTxt_(g) {
  return g.map(function (x) { return 'das ' + hm_(x[0]) + ' às ' + hm_(x[1]); }).join(' e ');
}

/* gatilho diário (7h): e-mail com os momentos sem ninguém de hoje e dos próximos 2 dias */
function alertaDiario() {
  _cfg = null; _memo = {};
  if (!sim_(cfg_().alerta_buracos)) return 0;
  var hoje = hoje_(), datas = [hoje, addDias_(hoje, 1), addDias_(hoje, 2)];
  var b = buracosDatas_(datas, mapaDias_(aba_('Dias').getDataRange().getValues()));
  if (!b.length) return 0;
  var linhas = b.map(function (x) { return '• ' + x.loja.nome + ', ' + rotulo_(x.data) + ': sem ninguém ' + faixasTxt_(x.faltas); });
  enviar_('Horas da Equipe: ' + b.length + (b.length > 1 ? ' momentos' : ' momento') + ' sem ninguém nos próximos dias',
    'Pela escala lançada no app:\n\n' + linhas.join('\n') +
    '\n\nAbra a aba Escala do app para escalar uma cobertura ou ajustar horários. Para parar este e-mail, desligue o alerta em Ajustes.');
  return b.length;
}

/* ===================== leitura das abas ===================== */

function aba_(nome) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nome);
  if (!sh) throw erro_('setup', 'Rode a função setup na planilha antes de usar o app');
  return sh;
}

function linhas_(nome) {
  var v = aba_(nome).getDataRange().getValues(), cab = ABAS[nome], out = [];
  for (var i = 1; i < v.length; i++) {
    var o = { _l: i + 1 };
    for (var j = 0; j < cab.length; j++) o[cab[j]] = v[i][j] === undefined || v[i][j] === null ? '' : v[i][j];
    out.push(o);
  }
  return out;
}

function escreverNovas_(sh, rows) {
  if (!rows.length) return;
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows);
}

function cfg_() {
  if (_cfg) return _cfg;
  var v = aba_('Config').getDataRange().getValues(), o = {};
  for (var i = 1; i < v.length; i++) {
    var k = String(v[i][0] || '').trim();
    if (k) o[k] = v[i][1] instanceof Date ? Utilities.formatDate(v[i][1], tz_(), 'yyyy-MM-dd') : String(v[i][1] === null || v[i][1] === undefined ? '' : v[i][1]).trim();
  }
  CONFIG_PADRAO.forEach(function (p) { if (!(p[0] in o)) o[p[0]] = p[1]; });
  _cfg = o;
  return o;
}

function setCfg_(patch) {
  var sh = aba_('Config'), v = sh.getDataRange().getValues(), pos = {};
  for (var i = 1; i < v.length; i++) pos[String(v[i][0]).trim()] = i + 1;
  Object.keys(patch).forEach(function (k) {
    if (pos[k]) sh.getRange(pos[k], 2).setNumberFormat('@').setValue(String(patch[k]));
    else {
      var d = (CONFIG_PADRAO.filter(function (p) { return p[0] === k; })[0] || [])[2] || '';
      escreverNovas_(sh, [[k, String(patch[k]), d]]);
      pos[k] = sh.getLastRow();
    }
  });
  _cfg = null;
}

function pubCfg_() {
  var c = cfg_();
  return { lancam: sim_(c.atendentes_lancam), inicio: data_(c.inicio_banco) || hoje_(), fech: fech_(), metaPadrao: minutos_(c.meta_padrao) || 2520, capa: url_(c.capa), hoje: hoje_() };
}

function fech_() {
  var n = parseInt(cfg_().dia_fechamento, 10);
  return isNaN(n) ? 26 : Math.max(0, Math.min(27, n));
}

function lojas_() {
  if (_memo.lojas) return _memo.lojas;
  _memo.lojas = linhas_('Lojas').filter(function (l) { return String(l.id).trim() && String(l.nome).trim(); })
    .map(function (l) {
      return { id: String(l.id).trim(), nome: String(l.nome).trim(), capa: url_(l.capa), ordem: Number(l.ordem) || 0, h: DIAS_H.map(function (k) { return horarioTxt_(l[k]); }) };
    })
    .sort(function (a, b) { return a.ordem - b.ordem; });
  return _memo.lojas;
}

function idsLojas_() {
  var o = {};
  lojas_().forEach(function (l) { o[l.id] = true; });
  return o;
}

function nomeLoja_(id) { return (lojas_().filter(function (l) { return l.id === id; })[0] || {}).nome || ''; }

function pubLoja_(l) { return { id: l.id, nome: l.nome, capa: l.capa, h: l.h }; }

function colabs_() {
  if (_memo.colabs) return _memo.colabs;
  var padrao = minutos_(cfg_().meta_padrao) || 2520;
  _memo.colabs = linhas_('Colaboradores').filter(function (c) { return String(c.id).trim() && String(c.nome).trim(); })
    .map(function (c) {
      var m = minutos_(c.meta_semanal);
      return { id: String(c.id).trim(), nome: String(c.nome).trim(), loja: String(c.loja).trim(), meta: m === null ? padrao : m, foto: url_(c.foto), ordem: Number(c.ordem) || 0, _l: c._l };
    });
  return _memo.colabs;
}

function colab_(id) {
  id = String(id || '');
  return colabs_().filter(function (c) { return c.id === id; })[0] || null;
}

function pubColab_(c) { return { id: c.id, nome: c.nome, loja: c.loja, meta: c.meta, foto: c.foto, ordem: c.ordem }; }

/* publico = visão do atendente: sem a observação do administrador */
function dias_(colabId, publico) {
  return linhas_('Dias').filter(function (d) { return !colabId || String(d.colab_id) === colabId; })
    .map(function (d) {
      var o = { data: data_(d.data), colab: String(d.colab_id), e: hora_(d.entrada), so: hora_(d.saida_almoco), vo: hora_(d.volta_almoco), s: hora_(d.saida), folga: sim_(d.folga),
        aus: aus_(d.ausencia), ab: minutos_(d.abono) || 0, cl: String(d.cobre_loja || '').trim(), ch: faixaTxt_(d.cobre_horario) };
      if (!publico) o.obs = String(d.obs || '').slice(0, 120);
      return o;
    })
    .filter(function (d) { return d.data && d.colab; });
}

function metas_(colabId) {
  return linhas_('Metas').filter(function (m) { return !colabId || String(m.colab_id) === colabId; })
    .map(function (m) { return { colab: String(m.colab_id), semana: data_(m.semana), meta: minutos_(m.meta) }; })
    .filter(function (m) { return m.semana && m.meta !== null; });
}

function pagos_(colabId) {
  return linhas_('Pagamentos').filter(function (p) { return String(p.id).trim() && (!colabId || String(p.colab_id) === colabId); })
    .map(function (p) { return { id: String(p.id), data: data_(p.data), colab: String(p.colab_id), min: minutos_(p.horas) || 0, tipo: /folga/i.test(String(p.tipo)) ? 'folga' : 'folha', obs: String(p.obs || '') }; });
}

function avisos_(n) {
  return linhas_('Avisos').slice(-n).reverse().map(function (a) {
    return { em: dataHora_(a.data_hora), colab: String(a.colab_id), nome: String(a.colaborador), loja: String(a.loja), tipo: String(a.tipo), txt: String(a.texto) };
  });
}

/* ===================== uma linha da aba Dias ===================== */

function reg_(row) {
  var g = function (j) { var x = row[j]; return x === null || x === undefined ? '' : x; };
  return {
    e: hora_(g(4)), so: hora_(g(5)), vo: hora_(g(6)), s: hora_(g(7)), folga: sim_(g(8)),
    aus: aus_(g(12)), ab: minutos_(g(13)) || 0, cl: String(g(14)).trim(), ch: faixaTxt_(g(15)), obs: String(g(16)).trim()
  };
}

function copia_(r) { return { e: r.e, so: r.so, vo: r.vo, s: r.s, folga: r.folga, aus: r.aus, ab: r.ab, cl: r.cl, ch: r.ch, obs: r.obs }; }

/* folga e ausência não se misturam. Abono e cobertura ficam guardados mesmo em dia de folga ou ausência
   (as contas os ignoram), para que desfazer a ausência devolva o dia como era */
function normaliza_(b) {
  if (b.aus) b.folga = false;
  if (!b.cl) b.ch = '';
  b.ab = b.ab || 0;
  return b;
}

/* horas que contam no dia: falta e ausência a confirmar não contam; atestado, férias e licença contam o abono informado */
function credito_(b) {
  if (b.folga || b.aus === 'falta' || b.aus === 'avisada') return 0;
  return (b.aus ? 0 : trabalhado_(b.e, b.so, b.vo, b.s)) + (b.ab || 0);
}

function chave_(x) { return [x.e, x.so, x.vo, x.s, x.folga ? 1 : 0, x.aus, x.ab || 0, x.cl, x.ch, x.obs].join('|'); }
function vazio_(x) { return !x.e && !x.so && !x.vo && !x.s && !x.folga && !x.aus && !x.ab && !x.cl && !x.obs; }

function linhaDia_(iso, c, b, quem) {
  var cred = credito_(b);
  return [iso, c.id, c.nome, c.loja, b.e, b.so, b.vo, b.s, b.folga ? 'SIM' : '', cred ? hhmm_(cred) : '', agora_(), quem,
    b.aus ? AUSENCIAS[b.aus] : '', b.ab ? hhmm_(b.ab) : '', b.cl || '', b.cl ? (b.ch || '') : '', b.obs || ''];
}

function aus_(v) {
  var s = String(v || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();
  if (!s) return '';
  if (/^falta/.test(s)) return 'falta';
  if (/^atestado/.test(s)) return 'atestado';
  if (/^ferias/.test(s)) return 'ferias';
  if (/^licen/.test(s)) return 'licenca';
  return 'avisada';
}

/* ===================== avisos e e-mail ===================== */

function aviso_(c, tipo, txt) {
  var lock = trava_();
  try { avisoSemTrava_(c, tipo, txt); } finally { lock.releaseLock(); }
}

function avisoSemTrava_(c, tipo, txt) {
  var sh = aba_('Avisos');
  escreverNovas_(sh, [[agora_(), c.id, c.nome, c.loja, tipo, String(txt).slice(0, 400)]]);
  var n = sh.getLastRow();
  if (n > 1500) sh.deleteRows(2, n - 1200);
}

function enviar_(assunto, corpo) {
  try {
    if (MailApp.getRemainingDailyQuota() < 1) return false;
    var para = String(cfg_().email_avisos || '').trim() || Session.getEffectiveUser().getEmail();
    if (!para) return false;
    MailApp.sendEmail(para, assunto, corpo);
    return true;
  } catch (e) {
    return false;
  }
}

/* mudança de horário: no máximo um e-mail a cada 15 min por atendente, a não ser que deixe uma unidade sem ninguém */
function emailHoras_(c, txt, buraco) {
  var cf = cfg_(), urgente = buraco && sim_(cf.alerta_buracos);
  if (!urgente && !sim_(cf.email_ativo)) return;
  var cache = CacheService.getScriptCache(), k = 'mail_' + c.id;
  if (!urgente && cache.get(k)) return;
  var loja = nomeLoja_(c.loja);
  var ok = enviar_(urgente ? 'Horas da Equipe: atenção, unidade vai ficar sem ninguém' : 'Horas da Equipe: ' + c.nome + ' alterou horários',
    c.nome + (loja ? ' (' + loja + ')' : '') + ' ' + txt + '.\n\n' +
    (urgente ? 'Abra a aba Escala do app para escalar uma cobertura.' : 'Abra o app para ver os detalhes. Este e-mail sai no máximo a cada 15 minutos por atendente; todas as alterações ficam na aba Avisos do app.'));
  if (ok) cache.put(k, '1', 900);
}

function emailAusencia_(c, txt, buraco, cancelou) {
  var cf = cfg_();
  if (!sim_(cf.email_ativo) && !(buraco && sim_(cf.alerta_buracos))) return;
  var loja = nomeLoja_(c.loja);
  enviar_('Horas da Equipe: ' + c.nome + (cancelou ? ' cancelou o aviso de ausência' : ' avisou ausência'),
    c.nome + (loja ? ' (' + loja + ')' : '') + ' ' + txt + '.\n\n' +
    (cancelou ? 'O dia voltou para a escala normal.' : 'Confirme no app se é falta, atestado, férias ou licença e, se precisar, escale uma cobertura na aba Escala.'));
}

function resumo_(muds) {
  var nomes = ['entrada', 'saída almoço', 'volta almoço', 'saída'];
  muds.sort(function (a, b) { return a.data < b.data ? -1 : 1; });
  if (muds.length > 2) return 'alterou os horários de ' + muds.map(function (m) { return rotulo_(m.data); }).join(', ');
  return 'alterou ' + muds.map(function (m) {
    var f = [];
    for (var j = 0; j < 4; j++) {
      var a = m.antes ? m.antes[j] : '', b = m.depois[j];
      if (a !== b) f.push(nomes[j] + ' ' + (a || '—') + ' → ' + (b || '—'));
    }
    var fa = m.antes ? m.antes[4] : false;
    if (fa !== m.depois[4]) f.push(m.depois[4] ? 'folga' : 'sem folga');
    return rotulo_(m.data) + ': ' + f.join(', ');
  }).join('; ');
}

function rotulo_(iso) { return DS[diaSemana_(iso)] + ' ' + iso.slice(8, 10) + '/' + iso.slice(5, 7); }

/* ===================== imagens no Drive ===================== */

function pasta_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('PASTA');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('Horas da Equipe - imagens');
  p.setProperty('PASTA', f.getId());
  return f;
}

function apagarImagem_(url) {
  var m = /[?&]id=([A-Za-z0-9_-]{10,})/.exec(String(url || ''));
  if (!m) return;
  try {
    var f = DriveApp.getFileById(m[1]), pais = f.getParents();
    if (pais.hasNext() && pais.next().getId() === pasta_().getId()) f.setTrashed(true);
  } catch (e) {}
}

/* ===================== sessão e segurança ===================== */

function segredo_() {
  var p = PropertiesService.getScriptProperties(), s = p.getProperty('SEGREDO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SEGREDO', s); }
  return s;
}

function assinar_(obj) {
  var corpo = Utilities.base64EncodeWebSafe(JSON.stringify(obj));
  return corpo + '.' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(corpo, segredo_()));
}

function sessao_(t) {
  var partes = String(t || '').split('.');
  if (partes.length !== 2) throw erro_('sessao', 'Entre de novo');
  if (Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(partes[0], segredo_())) !== partes[1]) throw erro_('sessao', 'Sessão inválida. Entre de novo');
  var o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(partes[0])).getDataAsString());
  if (!o.exp || o.exp < Date.now()) throw erro_('sessao', 'Sessão expirada. Entre de novo');
  var cf = cfg_();
  if (o.r === 'a') {
    if (o.h !== hashCurto_(cf.senha_admin)) throw erro_('sessao', 'A senha do admin mudou. Entre de novo');
  } else {
    if (o.h !== hashCurto_(cf.senha_atendentes)) throw erro_('sessao', 'A senha mudou. Entre de novo');
    if (!colab_(o.id)) throw erro_('sessao', 'Cadastro não encontrado');
  }
  return o;
}

function hashCurto_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s) + '|' + segredo_())).slice(0, 12);
}

function travado_(k) {
  if (Number(CacheService.getScriptCache().get('tent_' + k) || 0) >= 5) throw erro_('trava', 'Muitas tentativas. Espere 10 minutos e tente de novo');
}
function falhou_(k) {
  var c = CacheService.getScriptCache(), n = Number(c.get('tent_' + k) || 0) + 1;
  c.put('tent_' + k, String(n), 600);
}
function liberou_(k) { CacheService.getScriptCache().remove('tent_' + k); }

function trava_() {
  var l = LockService.getScriptLock();
  l.waitLock(20000);
  return l;
}

/* ===================== datas, horas e textos ===================== */

function tz_() {
  try { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'America/Sao_Paulo'; } catch (e) { return 'America/Sao_Paulo'; }
}
function hoje_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function agora_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm:ss'); }

function data_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  var s = String(v || '').trim(), m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : '';
}

function dataHora_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd HH:mm:ss');
  return String(v || '');
}

function hora_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'HH:mm');
  var m = /^([01]?\d|2[0-3]):([0-5]\d)/.exec(String(v || '').trim());
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}

function minutos_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
  var s = String(v).trim().toLowerCase().replace(/\s+/g, '').replace(/min$/, '');
  var m = /^(\d{1,3})(?:[h:](\d{1,2})?)?$/.exec(s);
  if (m && !(m[2] && Number(m[2]) > 59)) return Number(m[1]) * 60 + Number(m[2] || 0);
  m = /^(\d{1,3})[.,](\d{1,2})$/.exec(s);
  return m ? Math.round(parseFloat(m[1] + '.' + m[2]) * 60) : null;
}

function hhmm_(min) {
  min = Math.round(min || 0);
  var neg = min < 0;
  min = Math.abs(min);
  return (neg ? '-' : '') + Math.floor(min / 60) + ':' + ('0' + (min % 60)).slice(-2);
}

function hm_(min) { return ('0' + Math.floor(min / 60)).slice(-2) + ':' + ('0' + (min % 60)).slice(-2); }

/* faixa de horário "08:00-18:00" (aceita 8h-18h, 8:00 às 18:00) em minutos, ou null */
function faixa_(v) {
  var m = /^\s*(\d{1,2})(?:[:h](\d{2}))?h?\s*(?:-|–|às|as|a)\s*(\d{1,2})(?:[:h](\d{2}))?h?\s*$/i.exec(String(v || ''));
  if (!m) return null;
  var h1 = Number(m[1]), m1 = Number(m[2] || 0), h2 = Number(m[3]), m2 = Number(m[4] || 0);
  if (h1 > 23 || h2 > 23 || m1 > 59 || m2 > 59) return null;
  var a = h1 * 60 + m1, b = h2 * 60 + m2;
  return a < b ? [a, b] : null;
}
function faixaTxt_(v) { var f = faixa_(v); return f ? hm_(f[0]) + '-' + hm_(f[1]) : ''; }

/* horário de um dia da unidade: abertura-fechamento e, opcional, o intervalo em que fecha para almoço */
function horario_(v) {
  var p = String(v || '').split('/'), f = faixa_(p[0]);
  if (!f) return null;
  var a = p.length > 1 ? faixa_(p[1]) : null;
  return { f: f, p: a && a[0] > f[0] && a[1] < f[1] ? a : null };
}
function horarioTxt_(v) {
  var h = horario_(v);
  return h ? hm_(h.f[0]) + '-' + hm_(h.f[1]) + (h.p ? '/' + hm_(h.p[0]) + '-' + hm_(h.p[1]) : '') : '';
}
function janelas_(v) {
  var h = horario_(v);
  if (!h) return [];
  return h.p ? [[h.f[0], h.p[0]], [h.p[1], h.f[1]]] : [h.f];
}
function vazio7_() { return ['', '', '', '', '', '', '']; }
function coluna_(j) { return j < 26 ? String.fromCharCode(65 + j) : 'A' + String.fromCharCode(39 + j); }

function addDias_(iso, n) {
  var p = iso.split('-');
  return new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + n)).toISOString().slice(0, 10);
}
function diaSemana_(iso) {
  var p = iso.split('-');
  return new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]))).getUTCDay();
}
function segunda_(iso) { return addDias_(iso, -((diaSemana_(iso) + 6) % 7)); }

/* minutos trabalhados no dia: um horário menor que o anterior indica virada da meia-noite */
function trabalhado_(e, so, vo, s) {
  var prev = null, add = 0;
  var t = [e, so, vo, s].map(function (x) {
    var h = hora_(x);
    if (!h) return null;
    var v = Number(h.slice(0, 2)) * 60 + Number(h.slice(3)) + add;
    if (prev !== null && v < prev) { add += 1440; v += 1440; }
    prev = v;
    return v;
  });
  var p = t.filter(function (v) { return v !== null; });
  if (!p.length || t[0] === null || p[p.length - 1] - p[0] >= 1440) return 0;
  if (t[1] === null && t[2] === null) return t[3] === null ? 0 : t[3] - t[0];
  if (t[2] === null) return t[1] - t[0];
  if (t[1] === null) return 0;
  return (t[1] - t[0]) + (t[3] === null ? 0 : t[3] - t[2]);
}

function sim_(v) { return /^(sim|s|true|1|yes|x)$/i.test(String(v === null || v === undefined ? '' : v).trim()); }
function url_(v) { var s = String(v || '').trim(); return /^https:\/\//.test(s) ? s : ''; }
function slug_(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 24) || 'x';
}
