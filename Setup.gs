/**
 * Setup utilities: creates sheets & headers if missing.
 * Run Setup.install() once (from Apps Script editor) after attaching script to the spreadsheet.
 */
var Setup = (function() {

  const SHEETS = {
    CONFIG: 'Config',
    USERS: 'Usuarios',
    IMOVEIS: 'Imoveis',
    LEADS: 'Leads',
    MOVS: 'Movimentacoes',
    VISITAS: 'Visitas',
    SESSIONS: 'Sessions'
  };

  const HEADERS = {};
  HEADERS[SHEETS.CONFIG] = ['Lista','Valor','Ordem','Ativo?'];
  HEADERS[SHEETS.USERS] = ['email*','nome','role*','ativo? (SIM/NAO)','salt','senha_hash_sha256','criado_em','ultimo_login_em'];
  HEADERS[SHEETS.IMOVEIS] = ['id_imovel','codigo','nome*','tipo','endereco','unidade/apto','quartos','banheiros','vagas','preco','status*','observacoes','criado_em','atualizado_em'];
  HEADERS[SHEETS.LEADS] = ['id_lead','nome*','telefone*','email','origem','etapa_funil*','status (ABERTO/FECHADO/PERDIDO)','prioridade (BAIXA/MEDIA/ALTA)','imovel_id (FK)','imovel_nome (auto)','corretor_email*','ultimo_contato_em','observacoes','criado_em','atualizado_em'];
  HEADERS[SHEETS.MOVS] = ['id_mov','id_lead (FK)*','datahora*','tipo*','detalhe','corretor_email*','criado_em'];
  HEADERS[SHEETS.VISITAS] = ['id_visita','id_lead (FK)*','imovel_id (FK)*','inicio*','fim*','titulo_evento','calendar_event_id','corretor_email*','status (AGENDADA/CONCLUIDA/CANCELADA)','criado_em'];
  HEADERS[SHEETS.SESSIONS] = ['token_hash','email','role','expires_at','created_at'];

  const LISTS = {
    FUNIL_ETAPA: ['Novo','Contato feito','Qualificado','Visita agendada','Visitou','Proposta','Fechado','Perdido'],
    MOV_TIPO: ['Ligação','WhatsApp','E-mail','Follow-up','Visita agendada','Visita realizada','Proposta enviada','Fechado','Perdido'],
    IMOVEL_STATUS: ['Disponível','Reservado','Vendido','Alugado','Inativo'],
    USUARIO_ROLE: ['GESTOR','CORRETOR']
  };

  function install() {
    const ss = Db.ss();
    Object.keys(HEADERS).forEach(name => {
      const ws = Db.ensureSheet_(ss, name);
      Db.ensureHeaderRow_(ws, HEADERS[name]);
    });

    seedConfig_();
    cleanupSessions_();

    SpreadsheetApp.getUi().alert(
      'Setup concluído.\n\nPróximo passo:\n1) Execute Setup.bootstrapGestor() para criar/definir a senha do gestor.\n2) Depois, faça Deploy como Web App.'
    );
  }

  function seedConfig_() {
    const ws = Db.ws(SHEETS.CONFIG);
    const values = ws.getDataRange().getValues();
    if (values.length > 1) return;

    const rows = [];
    function pushList(listName, arr) {
      arr.forEach((v, i) => rows.push([listName, v, i+1, 'SIM']));
    }
    pushList('FUNIL_ETAPA', LISTS.FUNIL_ETAPA);
    pushList('MOV_TIPO', LISTS.MOV_TIPO);
    pushList('IMOVEL_STATUS', LISTS.IMOVEL_STATUS);
    pushList('USUARIO_ROLE', LISTS.USUARIO_ROLE);

    ws.getRange(2,1,rows.length,4).setValues(rows);
  }

  function bootstrapGestor() {
    const ui = SpreadsheetApp.getUi();
    const email = ui.prompt('Email do gestor (deve existir ou será criado):').getResponseText().trim();
    if (!email) return;
    const nome = ui.prompt('Nome do gestor:').getResponseText().trim() || 'Gestor';
    const senha = ui.prompt('Senha TEMPORÁRIA para o gestor (você poderá trocar depois):').getResponseText();
    if (!senha) return;

    Auth.upsertUserAsAdmin_({email: email, nome: nome, role: 'GESTOR', ativo: 'SIM', password: senha}, /*allowCreate*/ true);
    ui.alert('Gestor configurado: ' + email + '\nAgora você já consegue fazer login no Web App.');
  }

  function cleanupSessions_() {
    const ws = Db.ws(SHEETS.SESSIONS);
    const data = Db.readObjects_(ws);
    const now = Date.now();
    const keep = data.filter(r => Date.parse(r.expires_at || '') > now);
    Db.overwriteObjects_(ws, keep);
  }

  return {
    SHEETS: SHEETS,
    HEADERS: HEADERS,
    LISTS: LISTS,
    install: install,
    bootstrapGestor: bootstrapGestor
  };

})();