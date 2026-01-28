/**
 * Admin-only APIs (gestor): manage users.
 */
function api_listUsuarios(token) {
  const u = Auth.require(token);
  if (u.role !== 'GESTOR') throw new Error('Apenas gestor.');
  const ws = Db.ws(Setup.SHEETS.USERS);
  return { ok:true, items: Db.readObjects_(ws) };
}

function api_upsertUsuario(token, payload) {
  const u = Auth.require(token);
  if (u.role !== 'GESTOR') throw new Error('Apenas gestor.');
  // payload: {email,nome,role,ativo,password(optional)}
  const res = Auth.upsertUserAsAdmin_({
    email: payload.email,
    nome: payload.nome,
    role: payload.role,
    ativo: payload.ativo || 'SIM',
    password: payload.password || ''
  }, true);
  return { ok:true, result: res };
}