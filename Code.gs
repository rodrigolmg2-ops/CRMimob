/**
 * ImobCRM - Web App + Google Sheets (Apps Script)
 * Deploy as Web App. See README.md.
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ImobCRM')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- PUBLIC API (called from HTML via google.script.run) ----------

function api_ping() {
  return { ok: true, now: new Date().toISOString(), version: '1.0.0' };
}

function api_login(email, password) {
  return Auth.login(email, password);
}

function api_logout(token) {
  return Auth.logout(token);
}

function api_me(token) {
  const u = Auth.require(token);
  return { ok: true, user: { email: u.email, nome: u.nome, role: u.role } };
}

// Properties / Imóveis
function api_listImoveis(token) {
  Auth.require(token);
  return Imoveis.list();
}

function api_upsertImovel(token, payload) {
  const u = Auth.require(token);
  return Imoveis.upsert(u, payload);
}

// Leads
function api_listLeads(token, filters) {
  const u = Auth.require(token);
  return Leads.list(u, filters || {});
}

function api_upsertLead(token, payload) {
  const u = Auth.require(token);
  return Leads.upsert(u, payload);
}

// Movements
function api_listMovimentacoes(token, leadId) {
  const u = Auth.require(token);
  return Movs.list(u, leadId);
}

function api_addMovimentacao(token, payload) {
  const u = Auth.require(token);
  return Movs.add(u, payload);
}

// Visits (Agenda)
function api_scheduleVisita(token, payload) {
  const u = Auth.require(token);
  return Visitas.schedule(u, payload);
}

// Dashboard
function api_dashboard(token, scope) {
  const u = Auth.require(token);
  return Dash.dashboard(u, scope || 'SELF'); // SELF or GLOBAL or USER:<email>
}