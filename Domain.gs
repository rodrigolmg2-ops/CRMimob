/**
 * Domain objects: Imoveis, Leads, Movimentacoes, Visitas, Dashboard.
 */
var Imoveis = (function() {
  const SHEET = () => Setup.SHEETS.IMOVEIS;

  function list() {
    const ws = Db.ws(SHEET());
    const rows = Db.readObjects_(ws);
    return { ok:true, items: rows };
  }

  function upsert(user, payload) {
    const ws = Db.ws(SHEET());
    const lock = LockService.getDocumentLock();
    lock.waitLock(15000);
    try {
      const now = new Date().toISOString();
      const id = String(payload.id_imovel || '').trim();
      const obj = {
        'id_imovel': id || Db.newId_('IMV'),
        'codigo': String(payload.codigo||'').trim(),
        'nome*': String(payload.nome||'').trim(),
        'tipo': String(payload.tipo||'').trim(),
        'endereco': String(payload.endereco||'').trim(),
        'unidade/apto': String(payload.unidade||'').trim(),
        'quartos': payload.quartos || '',
        'banheiros': payload.banheiros || '',
        'vagas': payload.vagas || '',
        'preco': payload.preco || '',
        'status*': String(payload.status||'Disponível').trim(),
        'observacoes': String(payload.observacoes||'').trim(),
        'criado_em': payload.criado_em || now,
        'atualizado_em': now
      };

      const rowNum = Db.findRowById_(ws, 'id_imovel', obj['id_imovel']);
      if (rowNum) {
        Db.updateObjectById_(ws, 'id_imovel', obj);
        return { ok:true, item: obj, updated:true };
      } else {
        Db.appendObject_(ws, obj);
        return { ok:true, item: obj, created:true };
      }
    } finally {
      lock.releaseLock();
    }
  }

  return { list:list, upsert:upsert };
})();

var Leads = (function() {
  const SHEET = () => Setup.SHEETS.LEADS;

  function list(user, filters) {
    const ws = Db.ws(SHEET());
    let rows = Db.readObjects_(ws);

    // permissions: corretor sees only own leads
    if (user.role !== 'GESTOR') {
      rows = rows.filter(r => String(r['corretor_email*']).toLowerCase() === user.email.toLowerCase());
    } else if (filters && filters.corretor_email) {
      rows = rows.filter(r => String(r['corretor_email*']).toLowerCase() === String(filters.corretor_email).toLowerCase());
    }

    if (filters && filters.search) {
      const s = String(filters.search).toLowerCase();
      rows = rows.filter(r => (String(r['nome*']||'').toLowerCase().includes(s) ||
                               String(r['telefone*']||'').toLowerCase().includes(s) ||
                               String(r['email']||'').toLowerCase().includes(s)));
    }
    if (filters && filters.etapa_funil) {
      rows = rows.filter(r => String(r['etapa_funil*']) === String(filters.etapa_funil));
    }

    return { ok:true, items: rows };
  }

  function upsert(user, payload) {
    const ws = Db.ws(SHEET());
    const lock = LockService.getDocumentLock();
    lock.waitLock(15000);
    try {
      const now = new Date().toISOString();
      const id = String(payload.id_lead || '').trim();

      // owner: corretor always owns; gestor can set owner explicitly
      const owner = (user.role === 'GESTOR' && payload.corretor_email) ? String(payload.corretor_email).trim().toLowerCase() : user.email;

      const obj = {
        'id_lead': id || Db.newId_('LED'),
        'nome*': String(payload.nome||'').trim(),
        'telefone*': String(payload.telefone||'').trim(),
        'email': String(payload.email||'').trim(),
        'origem': String(payload.origem||'').trim(),
        'etapa_funil*': String(payload.etapa_funil||'Novo').trim(),
        'status (ABERTO/FECHADO/PERDIDO)': String(payload.status||'ABERTO').trim(),
        'prioridade (BAIXA/MEDIA/ALTA)': String(payload.prioridade||'MEDIA').trim(),
        'imovel_id (FK)': String(payload.imovel_id||'').trim(),
        'imovel_nome (auto)': String(payload.imovel_nome||'').trim(), // frontend can send, sheet has formula too
        'corretor_email*': owner,
        'ultimo_contato_em': payload.ultimo_contato_em || '',
        'observacoes': String(payload.observacoes||'').trim(),
        'criado_em': payload.criado_em || now,
        'atualizado_em': now
      };

      // Permission: corretor can only edit own lead
      const existingRow = Db.findRowById_(ws, 'id_lead', obj['id_lead']);
      if (existingRow && user.role !== 'GESTOR') {
        const existingOwner = String(ws.getRange(existingRow, 11).getValue() || '').toLowerCase();
        if (existingOwner !== user.email.toLowerCase()) throw new Error('Sem permissão para editar este lead.');
      }

      if (existingRow) {
        Db.updateObjectById_(ws, 'id_lead', obj);
        return { ok:true, item: obj, updated:true };
      } else {
        Db.appendObject_(ws, obj);
        return { ok:true, item: obj, created:true };
      }
    } finally {
      lock.releaseLock();
    }
  }

  return { list:list, upsert:upsert };
})();

var Movs = (function() {
  const SHEET = () => Setup.SHEETS.MOVS;
  const LEADS_SHEET = () => Setup.SHEETS.LEADS;

  function list(user, leadId) {
    const lead = _getLeadOrThrow_(user, leadId);
    const ws = Db.ws(SHEET());
    let rows = Db.readObjects_(ws).filter(r => String(r['id_lead (FK)*']) === String(leadId));
    rows.sort((a,b) => Date.parse(String(b['datahora*']||'')) - Date.parse(String(a['datahora*']||'')));
    return { ok:true, items: rows, lead: lead };
  }

  function add(user, payload) {
    const leadId = String(payload.id_lead || '').trim();
    _getLeadOrThrow_(user, leadId);

    const ws = Db.ws(SHEET());
    const lock = LockService.getDocumentLock();
    lock.waitLock(15000);
    try {
      const now = new Date().toISOString();
      const obj = {
        'id_mov': Db.newId_('MOV'),
        'id_lead (FK)*': leadId,
        'datahora*': payload.datahora || now,
        'tipo*': String(payload.tipo||'').trim(),
        'detalhe': String(payload.detalhe||'').trim(),
        'corretor_email*': user.email,
        'criado_em': now
      };
      Db.appendObject_(ws, obj);

      // update ultimo_contato_em on lead
      const wsL = Db.ws(LEADS_SHEET());
      const rowNum = Db.findRowById_(wsL, 'id_lead', leadId);
      if (rowNum) wsL.getRange(rowNum, 12).setValue(now);

      return { ok:true, item: obj };
    } finally {
      lock.releaseLock();
    }
  }

  function _getLeadOrThrow_(user, leadId) {
    const wsL = Db.ws(LEADS_SHEET());
    const rowNum = Db.findRowById_(wsL, 'id_lead', leadId);
    if (!rowNum) throw new Error('Lead não encontrado.');
    const leadObj = Db.readObjects_(wsL).find(r => String(r['id_lead']) === String(leadId));
    if (!leadObj) throw new Error('Lead não encontrado.');
    if (user.role !== 'GESTOR') {
      if (String(leadObj['corretor_email*']).toLowerCase() !== user.email.toLowerCase()) {
        throw new Error('Sem permissão para acessar este lead.');
      }
    }
    return leadObj;
  }

  return { list:list, add:add };
})();

var Visitas = (function() {
  const SHEET = () => Setup.SHEETS.VISITAS;
  const LEADS_SHEET = () => Setup.SHEETS.LEADS;

  function schedule(user, payload) {
    const leadId = String(payload.id_lead || '').trim();
    const imovelId = String(payload.imovel_id || '').trim();
    if (!leadId || !imovelId) throw new Error('Lead e imóvel são obrigatórios.');

    // permissions: user must own lead unless gestor
    const wsL = Db.ws(LEADS_SHEET());
    const leadRow = Db.findRowById_(wsL, 'id_lead', leadId);
    if (!leadRow) throw new Error('Lead não encontrado.');
    const leadObj = Db.readObjects_(wsL).find(r => String(r['id_lead']) === leadId);
    if (user.role !== 'GESTOR' && String(leadObj['corretor_email*']).toLowerCase() !== user.email.toLowerCase()) {
      throw new Error('Sem permissão para agendar visita neste lead.');
    }

    const startIso = String(payload.inicio || '').trim();
    const durationMin = Number(payload.duracao_min || 60);
    const notes = String(payload.observacoes || '').trim();

    const start = new Date(startIso);
    if (isNaN(start.getTime())) throw new Error('Data/hora inválida.');

    const end = new Date(start.getTime() + durationMin*60*1000);

    // Calendar: requires authorization. CalendarApp works on user's default calendar.
    const title = payload.titulo_evento || ('Visita - ' + (leadObj['nome*']||'Lead') + ' (' + (leadObj['imovel_nome (auto)']||imovelId) + ')');
    const event = CalendarApp.getDefaultCalendar().createEvent(title, start, end, { description: notes });

    const now = new Date().toISOString();
    const visitObj = {
      'id_visita': Db.newId_('VIS'),
      'id_lead (FK)*': leadId,
      'imovel_id (FK)*': imovelId,
      'inicio*': start.toISOString(),
      'fim*': end.toISOString(),
      'titulo_evento': title,
      'calendar_event_id': event.getId(),
      'corretor_email*': user.email,
      'status (AGENDADA/CONCLUIDA/CANCELADA)': 'AGENDADA',
      'criado_em': now
    };

    const ws = Db.ws(SHEET());
    const lock = LockService.getDocumentLock();
    lock.waitLock(15000);
    try {
      Db.appendObject_(ws, visitObj);
    } finally {
      lock.releaseLock();
    }

    // add movement "Visita agendada"
    Movs.add(user, { id_lead: leadId, tipo: 'Visita agendada', detalhe: title + ' | ' + start.toLocaleString(), datahora: now });

    // also update lead stage
    if (payload.atualizar_etapa) {
      Leads.upsert(user, {
        id_lead: leadId,
        nome: leadObj['nome*'],
        telefone: leadObj['telefone*'],
        email: leadObj['email'],
        origem: leadObj['origem'],
        etapa_funil: 'Visita agendada',
        status: leadObj['status (ABERTO/FECHADO/PERDIDO)'],
        prioridade: leadObj['prioridade (BAIXA/MEDIA/ALTA)'],
        imovel_id: leadObj['imovel_id (FK)'],
        imovel_nome: leadObj['imovel_nome (auto)'],
        corretor_email: leadObj['corretor_email*'],
        ultimo_contato_em: leadObj['ultimo_contato_em'],
        observacoes: leadObj['observacoes'],
        criado_em: leadObj['criado_em']
      });
    }

    return { ok:true, visita: visitObj };
  }

  return { schedule:schedule };
})();

var Dash = (function() {
  function dashboard(user, scope) {
    // scope: SELF (default), GLOBAL (gestor only), USER:<email> (gestor only)
    const leads = Db.readObjects_(Db.ws(Setup.SHEETS.LEADS));
    const movs = Db.readObjects_(Db.ws(Setup.SHEETS.MOVS));
    const visitas = Db.readObjects_(Db.ws(Setup.SHEETS.VISITAS));

    let filteredLeads = leads;
    if (scope === 'SELF' || user.role !== 'GESTOR') {
      filteredLeads = leads.filter(l => String(l['corretor_email*']).toLowerCase() === user.email.toLowerCase());
      scope = 'SELF';
    } else if (scope === 'GLOBAL') {
      // all
    } else if (String(scope).startsWith('USER:')) {
      const e = String(scope).slice(5).trim().toLowerCase();
      filteredLeads = leads.filter(l => String(l['corretor_email*']).toLowerCase() === e);
    } else {
      filteredLeads = leads.filter(l => String(l['corretor_email*']).toLowerCase() === user.email.toLowerCase());
      scope = 'SELF';
    }

    const leadIds = new Set(filteredLeads.map(l => String(l['id_lead'])));
    const filteredMovs = movs.filter(m => leadIds.has(String(m['id_lead (FK)*'])));
    const filteredVisitas = visitas.filter(v => leadIds.has(String(v['id_lead (FK)*'])));

    // counts by stage
    const byStage = {};
    filteredLeads.forEach(l => {
      const s = String(l['etapa_funil*']||'');
      byStage[s] = (byStage[s]||0) + 1;
    });

    // counts by status
    const byStatus = {};
    filteredLeads.forEach(l => {
      const s = String(l['status (ABERTO/FECHADO/PERDIDO)']||'');
      byStatus[s] = (byStatus[s]||0) + 1;
    });

    // movements by type (last 30 days)
    const since = Date.now() - 30*24*60*60*1000;
    const byMovType = {};
    filteredMovs.forEach(m => {
      const t = Date.parse(String(m['datahora*']||''));
      if (!t || t < since) return;
      const ty = String(m['tipo*']||'');
      byMovType[ty] = (byMovType[ty]||0) + 1;
    });

    // visits
    const byVisitStatus = {};
    filteredVisitas.forEach(v => {
      const st = String(v['status (AGENDADA/CONCLUIDA/CANCELADA)']||'');
      byVisitStatus[st] = (byVisitStatus[st]||0) + 1;
    });

    return {
      ok: true,
      scope: scope,
      totals: {
        leads: filteredLeads.length,
        movs30d: Object.values(byMovType).reduce((a,b)=>a+b,0),
        visitas: filteredVisitas.length
      },
      byStage: byStage,
      byStatus: byStatus,
      byMovType30d: byMovType,
      byVisitStatus: byVisitStatus
    };
  }

  return { dashboard: dashboard };
})();