/**
 * Auth: email+senha (hash SHA-256 + salt). Session tokens stored in Sessions sheet.
 */
var Auth = (function() {
  const USERS_SHEET = () => Setup.SHEETS.USERS;
  const SESS_SHEET = () => Setup.SHEETS.SESSIONS;

  function sha256_(text) {
    const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
    return Utilities.base64Encode(bytes);
  }

  function salt_() {
    const chars = 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
    let s = '';
    for (let i=0;i<16;i++) s += chars.charAt(Math.floor(Math.random()*chars.length));
    return s;
  }

  function passHash_(password, salt) {
    return sha256_(password + '|' + salt);
  }

  function token_() {
    const chars = 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
    let t = '';
    for (let i=0;i<40;i++) t += chars.charAt(Math.floor(Math.random()*chars.length));
    return t;
  }

  function getUser_(email) {
    const ws = Db.ws(USERS_SHEET());
    const rows = Db.readObjects_(ws);
    const r = rows.find(x => String(x['email*']).toLowerCase() === String(email).toLowerCase());
    if (!r) return null;
    return normalizeUserRow_(r);
  }

  function normalizeUserRow_(row) {
    return {
      email: String(row['email*'] || '').trim(),
      nome: String(row['nome'] || '').trim(),
      role: String(row['role*'] || '').trim(),
      ativo: String(row['ativo? (SIM/NAO)'] || '').trim(),
      salt: String(row['salt'] || ''),
      senhaHash: String(row['senha_hash_sha256'] || ''),
      criadoEm: row['criado_em'],
      ultimoLoginEm: row['ultimo_login_em']
    };
  }

  function login(email, password) {
    email = String(email || '').trim().toLowerCase();
    password = String(password || '');
    if (!email || !password) return { ok:false, error:'Email e senha são obrigatórios.' };

    const u = getUser_(email);
    if (!u) return { ok:false, error:'Usuário não encontrado.' };
    if (u.ativo !== 'SIM') return { ok:false, error:'Usuário inativo.' };

    const expected = u.senhaHash || '';
    const actual = passHash_(password, u.salt || '');
    if (!expected || expected !== actual) return { ok:false, error:'Senha inválida.' };

    const token = token_();
    const tokenHash = sha256_(token);
    const expires = new Date(Date.now() + 12*60*60*1000).toISOString(); // 12h

    const wsS = Db.ws(SESS_SHEET());
    Db.appendObject_(wsS, {
      'token_hash': tokenHash,
      'email': u.email,
      'role': u.role,
      'expires_at': expires,
      'created_at': new Date().toISOString()
    });

    // update ultimo_login
    const wsU = Db.ws(USERS_SHEET());
    const rowNum = Db.findRowById_(wsU, 'email*', u.email);
    if (rowNum) wsU.getRange(rowNum, 8).setValue(new Date().toISOString());

    return { ok:true, token: token, user: { email:u.email, nome:u.nome, role:u.role } };
  }

  function logout(token) {
    const wsS = Db.ws(SESS_SHEET());
    const rows = Db.readObjects_(wsS);
    const h = sha256_(String(token||''));
    const kept = rows.filter(r => String(r['token_hash']) !== h);
    Db.overwriteObjects_(wsS, kept);
    return { ok:true };
  }

  function require(token) {
    const wsS = Db.ws(SESS_SHEET());
    const rows = Db.readObjects_(wsS);
    const h = sha256_(String(token||''));
    const now = Date.now();
    const sess = rows.find(r => String(r['token_hash']) === h);
    if (!sess) throw new Error('Sessão inválida. Faça login novamente.');
    const exp = Date.parse(String(sess['expires_at']||''));
    if (!exp || exp <= now) throw new Error('Sessão expirada. Faça login novamente.');

    const u = getUser_(sess['email']);
    if (!u) throw new Error('Usuário não existe mais.');
    return u;
  }

  // Admin action (gestor)
  function upsertUserAsAdmin_(payload, allowCreate) {
    const email = String(payload.email||'').trim().toLowerCase();
    const nome = String(payload.nome||'').trim();
    const role = String(payload.role||'').trim();
    const ativo = String(payload.ativo||'SIM').trim();
    const password = String(payload.password||'');

    if (!email) throw new Error('Email é obrigatório.');
    if (!role) throw new Error('Role é obrigatório.');

    const ws = Db.ws(USERS_SHEET());
    const existingRow = Db.findRowById_(ws, 'email*', email);

    const salt = existingRow ? ws.getRange(existingRow, 5).getValue() : salt_();
    const hash = password ? passHash_(password, salt) : (existingRow ? ws.getRange(existingRow, 6).getValue() : '');

    const obj = {
      'email*': email,
      'nome': nome,
      'role*': role,
      'ativo? (SIM/NAO)': ativo,
      'salt': salt,
      'senha_hash_sha256': hash,
      'criado_em': existingRow ? ws.getRange(existingRow, 7).getValue() : new Date().toISOString(),
      'ultimo_login_em': existingRow ? ws.getRange(existingRow, 8).getValue() : ''
    };

    if (existingRow) {
      Db.updateObjectById_(ws, 'email*', obj);
      return { ok:true, updated:true };
    }
    if (!allowCreate) throw new Error('Usuário não existe.');
    Db.appendObject_(ws, obj);
    return { ok:true, created:true };
  }

  return {
    login: login,
    logout: logout,
    require: require,
    upsertUserAsAdmin_: upsertUserAsAdmin_
  };
})();