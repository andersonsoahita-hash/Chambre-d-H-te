/* Villa Anjara-Soa : serveur (Google Apps Script) · by Stephen
   Synchronisation entre appareils + accès sur validation de l'administrateur principal.

   INSTALLATION (une seule fois, dans le Google Sheet de la villa : Extensions > Apps Script)
   1. Colle ce code. Remplace PRINCIPAL_EMAIL ci-dessous par l'adresse e-mail de l'administrateur principal.
   2. Enregistre, choisis la fonction « installer », clique Exécuter, accepte les autorisations.
      Le code d'installation (à usage unique, 24 h) apparaît dans l'onglet « Installation ».
   3. Déployer > Nouveau déploiement > Application Web > Exécuter en tant que : moi > Accès : tout le monde.
   4. Copie l'adresse qui finit par /exec dans l'application (Réglages > Synchronisation), avec l'e-mail principal et le code d'installation.

   ENSUITE : une personne ouvre le lien de l'application, demande l'accès, l'administrateur principal valide dans
   Réglages > Accès, et la personne reçoit par e-mail un code valable 15 minutes, utilisable une seule fois. */

var PRINCIPAL_EMAIL = 'andersonsoahita@gmail.com';

var V = { sync: 'Données', users: 'Utilisateurs', dev: 'Appareils', codes: 'Codes', inst: 'Installation', res: 'Réservations' };
var JOURS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];
var MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
var CODE_MIN = 15;
var PERM_ALL = ['money', 'bil', 'msg', 'jrn', 'cli', 'set'], PERM_DEF = ['money', 'bil', 'msg', 'jrn', 'cli'];
function permsOf_(u) {
  if (u.role === 'principal') return PERM_ALL.slice();
  if (u.role !== 'admin') return [];
  try { var a = JSON.parse(u.note); if (Array.isArray(a)) return a.filter(function (x) { return PERM_ALL.indexOf(x) >= 0; }); } catch (e) {}
  return PERM_DEF.slice();
}
function setPerms_(u, role, perms) {
  u.note = role === 'admin' ? JSON.stringify((Array.isArray(perms) ? perms : PERM_DEF).filter(function (x) { return PERM_ALL.indexOf(x) >= 0; })) : '';
}
function has_(who, k) { return who.vrole === 'principal' || (who.perms || []).indexOf(k) >= 0; }
function esc_(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

function sh_(n) { var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName(n); if (!s) s = ss.insertSheet(n); return s; }
function prop_() { return PropertiesService.getScriptProperties(); }
function okMail_(e) { return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(String(e || '').trim()) && String(e).length < 120; }
function norm_(e) { return String(e || '').trim().toLowerCase(); }
function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2); }).join(''); }
function sha_(t) {
  var p = prop_(), salt = p.getProperty('salt'); if (!salt) { salt = Utilities.getUuid(); p.setProperty('salt', salt); }
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + t));
}
function code_() { return String(100000 + Math.floor(Math.random() * 900000)); }
function tok_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); }

function installer() {
  if (!okMail_(PRINCIPAL_EMAIL) || PRINCIPAL_EMAIL === 'ton.adresse@gmail.com') throw new Error('Remplace PRINCIPAL_EMAIL en haut du script par ton adresse e-mail, puis relance « installer ».');
  var d = sh_(V.sync);
  if (d.getLastRow() < 1) d.getRange(1, 1, 1, 7).setValues([['seq', 'type', 'id', 'm', 'json', 'appareil', 'heure']]);
  d.getRange('B:E').setNumberFormat('@'); d.setFrozenRows(1);
  var u = sh_(V.users);
  if (u.getLastRow() < 1) u.getRange(1, 1, 1, 9).setValues([['Adresse e-mail', 'Nom', 'Rôle', 'Statut', 'Demandé le', 'Demande', 'Note', 'Lien utilisé', 'Nouvel appareil']]);
  u.getRange('A:I').setNumberFormat('@'); u.setFrozenRows(1);
  var v = sh_(V.dev); if (v.getLastRow() < 1) v.getRange(1, 1, 1, 6).setValues([['Empreinte', 'Adresse e-mail', 'Rôle', 'Appareil', 'Créé le', 'Dernier usage']]);
  v.getRange('A:F').setNumberFormat('@');
  var c = sh_(V.codes); if (c.getLastRow() < 1) c.getRange(1, 1, 1, 5).setValues([['Adresse e-mail', 'Empreinte', 'Expire (ms)', 'Essais', 'Rôle']]);
  c.getRange('A:E').setNumberFormat('@');
  var r = sh_(V.res); if (r.getLastRow() < 1) majReservations_([]);
  var rows = users_(), pe = norm_(PRINCIPAL_EMAIL);
  if (!rows.some(function (x) { return x.email === pe; })) sh_(V.users).appendRow([pe, 'Administrateur principal', 'principal', 'actif', '', '', '', '', '']);
  if (!prop_().getProperty('cle_hash')) nouvelleCleAdmin();
  try { d.hideSheet(); v.hideSheet(); c.hideSheet(); } catch (e) {}
  return 'Installé. Ta clé admin est dans l\'onglet « Installation ».';
}
function cleAlea_() {
  var al = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', out = '';
  for (var i = 0; i < 12; i++) { out += al.charAt(Math.floor(Math.random() * al.length)); if (i % 4 === 3 && i < 11) out += '-'; }
  return out;
}
function cleNorm_(t) { return String(t || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function nouvelleCleAdmin() {
  var pe = norm_(PRINCIPAL_EMAIL), cle = cleAlea_();
  prop_().setProperty('cle_hash', sha_('cle|' + cleNorm_(cle)));
  var i = sh_(V.inst);
  i.clear(); i.getRange('A1:B1').setValues([['Clé admin', cle]]);
  i.getRange('A2').setValue('Ta clé personnelle d\'administrateur principal : elle ne change pas et ne s\'utilise qu\'avec ' + pe + '. Garde-la secrète (ne la partage jamais). Saisis-la sur l\'écran « J\'ai déjà un code ». Pour en générer une nouvelle (l\'ancienne cesse de marcher) : fonction « nouvelleCleAdmin ».');
  i.getRange('B1').setNumberFormat('@').setFontSize(18).setFontWeight('bold');
  console.log('TA CLÉ ADMIN : ' + cle);
  return cle;
}
function nouveauCodeInstallation() { return nouvelleCleAdmin(); }

function doGet() { return ContentService.createTextOutput('Villa Anjara-Soa : serveur actif'); }
function doPost(e) {
  var out;
  try { out = route_(JSON.parse(e.postData.contents)); }
  catch (err) { out = { ok: false, erreur: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- utilisateurs, codes, appareils ---------- */
function users_() {
  var s = sh_(V.users), n = s.getLastRow(), out = [];
  if (n < 2) return out;
  s.getRange(2, 1, n - 1, 9).getValues().forEach(function (r, i) {
    out.push({ row: i + 2, email: norm_(r[0]), nom: String(r[1] || ''), role: String(r[2] || ''), statut: String(r[3] || ''), at: String(r[4] || ''), rid: String(r[5] || ''), note: String(r[6] || ''), page: String(r[7] || ''), nv: String(r[8] || '') });
  });
  return out;
}
function userSave_(u) { sh_(V.users).getRange(u.row, 1, 1, 9).setValues([[u.email, u.nom, u.role, u.statut, u.at, u.rid, u.note, u.page || '', u.nv || '']]); }
function userFind_(email) { var e = norm_(email), l = users_(); for (var i = 0; i < l.length; i++) if (l[i].email === e) return l[i]; return null; }
function userAdd_(u) { sh_(V.users).appendRow([u.email, u.nom, u.role, u.statut, u.at, u.rid, u.note, u.page || '', u.nv || '']); }

function codeSet_(email, code, role, minutes) {
  var s = sh_(V.codes), n = s.getLastRow(), e = norm_(email);
  if (n > 1) {
    var rows = s.getRange(2, 1, n - 1, 5).getValues(), keep = rows.filter(function (r) { return norm_(r[0]) !== e && +r[2] > Date.now(); });
    s.getRange(2, 1, n - 1, 5).clearContent();
    if (keep.length) s.getRange(2, 1, keep.length, 5).setValues(keep);
  }
  s.appendRow([e, sha_(e + '|' + code), Date.now() + minutes * 60000, 0, role]);
}
function codeCheck_(email, code) {
  var s = sh_(V.codes), n = s.getLastRow(), e = norm_(email);
  if (n < 2) return null;
  var rows = s.getRange(2, 1, n - 1, 5).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (norm_(rows[i][0]) !== e) continue;
    var row = i + 2;
    if (+rows[i][2] < Date.now()) { s.deleteRow(row); return { erreur: 'code_expire' }; }
    if (+rows[i][3] >= 5) { s.deleteRow(row); return { erreur: 'code_bloque' }; }
    if (String(rows[i][1]) === sha_(e + '|' + String(code).trim())) { var role = String(rows[i][4]); s.deleteRow(row); return { role: role }; }
    s.getRange(row, 4).setValue(+rows[i][3] + 1);
    return { erreur: 'code_incorrect' };
  }
  return { erreur: 'code_incorrect' };
}
function mailCode_(email, nom, code, motif) {
  var intro = motif === 'connexion' ? 'Voici votre code pour terminer la connexion à l\'application.' : 'Votre demande d\'accès a été validée.';
  var texte = 'Bonjour' + (nom ? ' ' + nom : '') + ',\n\n' + intro + '\n\nVotre code : ' + code + '\n\nIl est valable ' + CODE_MIN + ' minutes et ne peut être utilisé qu\'une seule fois. Saisissez-le dans l\'application, sur la page d\'accès.\n\nSi vous n\'êtes pas à l\'origine de cette demande, ignorez ce message.\n\nVilla Anjara-Soa';
  var html = '<div style="font-family:Arial,Helvetica,sans-serif;max-width:520px;margin:0 auto;color:#14233F">' +
    '<div style="background:#14233F;color:#fff;padding:28px 24px;border-radius:18px 18px 0 0;text-align:center"><div style="font-size:11px;letter-spacing:5px;opacity:.8">DIEGO-SUAREZ</div><div style="font-size:23px;letter-spacing:5px;margin-top:8px">VILLA ANJARA-SOA</div><div style="height:2px;width:80px;background:#F2B83A;margin:14px auto 0"></div></div>' +
    '<div style="padding:26px 24px;background:#F4F7FB;border-radius:0 0 18px 18px;line-height:1.55"><p style="margin:0 0 10px;font-size:17px">Bonjour' + (nom ? ' ' + esc_(nom) : '') + ',</p><p style="margin:0 0 18px">' + esc_(intro) + '</p>' +
    '<div style="background:#fff;border:1px solid #D6DEE8;border-radius:16px;padding:20px;text-align:center;margin:0 0 18px"><div style="font-size:12px;letter-spacing:3px;color:#5B6B80">VOTRE CODE</div><div style="font-size:40px;font-weight:bold;letter-spacing:10px;margin:8px 0 4px;color:#14233F">' + code + '</div><div style="font-size:13px;color:#5B6B80">Valable ' + CODE_MIN + ' minutes · usage unique</div></div>' +
    '<p style="margin:0 0 14px">Saisissez-le dans l\'application, sur la page d\'accès.</p>' +
    '<p style="margin:0;font-size:12px;color:#5B6B80">Si vous n\'êtes pas à l\'origine de cette demande, ignorez ce message : sans ce code, personne ne peut entrer.</p></div><p style="text-align:center;font-size:11px;color:#8896A8;margin:12px 0 0">by Stephen</p></div>';
  MailApp.sendEmail({ to: email, subject: 'Votre code d\'accès à la Villa Anjara-Soa', body: texte, htmlBody: html, name: 'Villa Anjara-Soa' });
}
function limite_(cle, max, secondes) {
  var c = CacheService.getScriptCache(), n = +(c.get(cle) || 0);
  if (n >= max) return false;
  c.put(cle, String(n + 1), secondes); return true;
}
function principalMail_() { return norm_(PRINCIPAL_EMAIL); }

/* ---------- actions publiques ---------- */
function demande_(q) {
  var email = norm_(q.email), nom = String(q.nom || '').replace(/[\r\n<>]/g, ' ').trim().slice(0, 60);
  if (!okMail_(email)) return { ok: false, erreur: 'email_invalide' };
  if (nom.length < 2) return { ok: false, erreur: 'nom_requis' };
  if (!limite_('rq_' + email, 4, 3600) || !limite_('rq_all', 60, 3600)) return { ok: false, erreur: 'trop_essais' };
  var u = userFind_(email), rid = Utilities.getUuid().replace(/-/g, '').slice(0, 16), now = new Date().toISOString();
  if (u && (u.role === 'principal' || u.statut === 'bloqué')) return { ok: false, erreur: 'demande_refusee' };
  var pg = q.page === 'resp' ? 'resp' : 'admin';
  if (u && u.statut === 'actif') {
    u.nv = '1'; u.rid = rid; u.at = now; userSave_(u);
    if (limite_('np_' + email, 1, 600)) { try { MailApp.sendEmail(principalMail_(), 'Nouvel appareil : ' + u.nom, u.nom + ' (' + email + ') demande à utiliser un nouvel appareil.\n\nOuvre l\'application, Réglages > Accès, pour l\'autoriser ou le refuser.', { name: 'Villa Anjara-Soa' }); } catch (e) {} }
    return { ok: true, etat: 'attente', rid: rid };
  }
  if (u && u.statut === 'invité') {
    u.nom = nom || u.nom; u.statut = 'validé'; u.rid = rid; u.at = now; userSave_(u);
    var code = code_(); codeSet_(email, code, u.role, CODE_MIN); mailCode_(email, u.nom, code);
    return { ok: true, etat: 'valide', rid: rid };
  }
  if (u) { u.nom = nom; u.statut = 'attente'; u.rid = rid; u.at = now; u.page = pg; userSave_(u); }
  else userAdd_({ email: email, nom: nom, role: '', statut: 'attente', at: now, rid: rid, note: '', page: pg });
  if (limite_('np_' + email, 1, 600)) {
    try { MailApp.sendEmail(principalMail_(), 'Demande d\'accès : ' + nom, nom + ' (' + email + ') demande l\'accès à l\'application de la Villa Anjara-Soa.\n\nOuvre l\'application, Réglages > Accès, pour valider ou refuser.', { name: 'Villa Anjara-Soa' }); } catch (e) {}
  }
  return { ok: true, etat: 'attente', rid: rid };
}
function statut_(q) {
  var u = userFind_(q.email);
  if (!u || !q.rid || u.rid !== String(q.rid)) return { ok: true, etat: 'inconnu' };
  var m = { 'attente': 'attente', 'validé': 'valide', 'actif': 'actif', 'refusé': 'refuse', 'invité': 'attente' };
  if (u.statut === 'actif') return { ok: true, etat: u.nv === '1' ? 'attente' : u.nv === '2' ? 'valide' : u.nv === '3' ? 'refuse' : 'inconnu' };
  return { ok: true, etat: m[u.statut] || 'inconnu' };
}
function connecter_(q) {
  var email = norm_(q.email);
  if (!okMail_(email) || !q.code) return { ok: false, erreur: 'code_incorrect' };
  if (!limite_('cx_' + email, 15, 3600) || !limite_('cx_all', 200, 3600)) return { ok: false, erreur: 'trop_essais' };
  var u0 = userFind_(email);
  if (u0 && u0.statut === 'bloqué') return { ok: false, erreur: 'acces_coupe' };
  var dv = sh_(V.dev), dn = dv.getLastRow(), nb = 0;
  if (u0 && dn > 1) dv.getRange(2, 2, dn - 1, 1).getValues().forEach(function (r) { if (norm_(r[0]) === email) nb++; });
  if (u0 && nb >= (u0.role === 'principal' ? 6 : 3)) return { ok: false, erreur: 'trop_appareils' };
  var r, ch = prop_().getProperty('cle_hash');
  if (u0 && u0.role === 'principal' && ch && cleNorm_(q.code).length >= 12) {
    if (!limite_('cle_' + email, 8, 3600)) return { ok: false, erreur: 'trop_essais' };
    if (sha_('cle|' + cleNorm_(q.code)) !== ch) return { ok: false, erreur: 'code_incorrect' };
    if (!limite_('cm_' + email, 6, 3600)) return { ok: false, erreur: 'trop_essais' };
    var cp = code_(); codeSet_(email, cp, 'principal', CODE_MIN);
    try { mailCode_(email, u0.nom, cp, 'connexion'); } catch (e) { return { ok: false, erreur: 'mail_refuse: ' + e.message }; }
    return { ok: true, etape: 'code', now: Date.now() };
  } else r = codeCheck_(email, q.code);
  if (!r || r.erreur) return { ok: false, erreur: r ? r.erreur : 'code_incorrect' };
  var u = userFind_(email);
  if (!u) return { ok: false, erreur: 'code_incorrect' };
  if (r.role === 'principal' && u.role !== 'principal') return { ok: false, erreur: 'code_incorrect' };
  u.statut = 'actif'; u.nv = ''; if (!u.role) u.role = r.role || 'resp'; userSave_(u);
  var tok = tok_(), nomApp = String((q.device && q.device.nom) || '').slice(0, 60);
  sh_(V.dev).appendRow([sha_('t|' + tok), email, u.role, nomApp, new Date().toISOString(), new Date().toISOString()]);
  return { ok: true, tok: tok, role: roleApp_(u.role), perms: permsOf_(u), nom: u.nom, email: email, now: Date.now() };
}
function roleApp_(r) { return r === 'resp' ? 'staff' : r; }

function auth_(q) {
  var tok = String(q.tok || ''); if (tok.length < 40) return { ok: false, erreur: 'non_autorise' };
  var s = sh_(V.dev), n = s.getLastRow(); if (n < 2) return { ok: false, erreur: 'non_autorise' };
  var h = sha_('t|' + tok), rows = s.getRange(2, 1, n - 1, 6).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) !== h) continue;
    var u = userFind_(rows[i][1]);
    if (!u || u.statut !== 'actif') return { ok: false, erreur: 'non_autorise' };
    if (Date.now() - new Date(String(rows[i][5])).getTime() > 600000) s.getRange(i + 2, 6).setValue(new Date().toISOString());
    return { ok: true, role: roleApp_(u.role), vrole: u.role, perms: permsOf_(u), nom: u.nom, email: u.email, dev: h };
  }
  return { ok: false, erreur: 'non_autorise' };
}

function route_(q) {
  var a = q.action;
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    if (a === 'demande') return demande_(q);
    if (a === 'statut') return statut_(q);
    if (a === 'connecter') return connecter_(q);
    var who = auth_(q); if (!who.ok) return who;
    if (a === 'ping') return { ok: true, role: who.role, vrole: who.vrole, perms: who.perms, nom: who.nom, now: Date.now() };
    if (a === 'sync') return sync_(q, who);
    if (a === 'mail') return mail_(q, who);
    if (a === 'pdf_lien') return pdfLien_(q, who);
    if (a === 'wa_envoi') return waEnvoi_(q, who);
    if (a === 'wa_cfg') return waCfg_(q, who);
    if (a === 'auto') return auto_(q, who);
    if (a.indexOf('acces_') === 0) return acces_(a, q, who);
    return { ok: false, erreur: 'action_inconnue' };
  } finally { lock.releaseLock(); }
}

/* ---------- gestion des accès (administrateur principal) ---------- */
function acces_(a, q, who) {
  if (who.vrole !== 'principal') return { ok: false, erreur: 'interdit' };
  var email = norm_(q.email), u = email ? userFind_(email) : null, role = q.role === 'admin' ? 'admin' : 'resp';
  if (a === 'acces_liste') {
    var d = sh_(V.dev), n = d.getLastRow(), devs = n > 1 ? d.getRange(2, 1, n - 1, 6).getValues() : [], cnt = {}, lst = {}, der = {};
    devs.forEach(function (r) {
      var e = norm_(r[1]); cnt[e] = (cnt[e] || 0) + 1;
      (lst[e] = lst[e] || []).push({ ref: String(r[0]).slice(0, 12), nom: String(r[3] || 'Appareil'), der: String(r[5] || ''), ici: String(r[0]) === who.dev });
      if (!der[e] || String(r[5]) > der[e]) der[e] = String(r[5] || '');
    });
    return { ok: true, users: users_().filter(function (x) { return x.statut !== 'retiré'; }).map(function (x) { return { email: x.email, nom: x.nom, role: x.role, statut: x.nv === '1' ? 'attente' : x.statut, nouvel: x.nv === '1', at: x.at, page: x.page, appareils: cnt[x.email] || 0, liste: lst[x.email] || [], der: der[x.email] || '', perms: permsOf_(x) }; }) };
  }
  if (a === 'acces_bloquer' || a === 'acces_reactiver') {
    if (!u || u.role === 'principal') return { ok: false, erreur: 'interdit' };
    u.statut = a === 'acces_bloquer' ? 'bloqué' : 'actif'; userSave_(u); return { ok: true };
  }
  if (a === 'acces_liberer' || a === 'acces_appareil') {
    if (!u || u.role === 'principal') return { ok: false, erreur: 'interdit' };
    var s3 = sh_(V.dev), n3 = s3.getLastRow();
    if (n3 > 1) {
      var r3 = s3.getRange(2, 1, n3 - 1, 6).getValues(), ref = String(q.ref || '');
      var keep3 = r3.filter(function (r) { return !(norm_(r[1]) === email && (a === 'acces_liberer' || String(r[0]).slice(0, 12) === ref)); });
      s3.getRange(2, 1, n3 - 1, 6).clearContent();
      if (keep3.length) s3.getRange(2, 1, keep3.length, 6).setValues(keep3);
    }
    return { ok: true };
  }
  if (a === 'acces_valider') {
    if (u && u.statut === 'actif' && u.nv === '1' && u.role !== 'principal') {
      u.nv = '2'; userSave_(u); var cn = code_(); codeSet_(u.email, cn, u.role, CODE_MIN);
      try { mailCode_(u.email, u.nom, cn); } catch (e) { return { ok: false, erreur: 'mail_refuse: ' + e.message }; }
      return { ok: true };
    }
    if (!u || u.role === 'principal' || ['attente', 'invité', 'validé'].indexOf(u.statut) < 0) return { ok: false, erreur: 'demande_introuvable' };
    u.role = role; setPerms_(u, role, q.perms); u.statut = 'validé'; userSave_(u);
    var code = code_(); codeSet_(u.email, code, role, CODE_MIN);
    try { mailCode_(u.email, u.nom, code); } catch (e) { return { ok: false, erreur: 'mail_refuse: ' + e.message }; }
    return { ok: true };
  }
  if (a === 'acces_refuser') {
    if (!u || u.role === 'principal') return { ok: false, erreur: 'demande_introuvable' };
    if (u.statut === 'actif') { u.nv = '3'; userSave_(u); return { ok: true }; }
    u.statut = 'refusé'; userSave_(u); return { ok: true };
  }
  if (a === 'acces_inviter') {
    if (!okMail_(email)) return { ok: false, erreur: 'email_invalide' };
    var nom = String(q.nom || '').replace(/[\r\n<>]/g, ' ').trim().slice(0, 60);
    if (u && u.role === 'principal') return { ok: false, erreur: 'interdit' };
    if (u && u.statut === 'actif') { u.role = role; userSave_(u); updDevRole_(email, role); return { ok: true, deja: true }; }
    if (u) { u.nom = nom || u.nom; u.role = role; u.statut = 'invité'; userSave_(u); }
    else userAdd_({ email: email, nom: nom, role: role, statut: 'invité', at: new Date().toISOString(), rid: '', note: '' });
    if (q.lien && /^https:\/\//.test(String(q.lien))) {
      try { MailApp.sendEmail(email, 'Invitation : Villa Anjara-Soa', 'Bonjour' + (nom ? ' ' + nom : '') + ',\n\nVous êtes invité(e) à utiliser l\'application de la Villa Anjara-Soa.\n\nOuvrez ce lien, puis demandez l\'accès avec cette adresse e-mail : vous recevrez aussitôt un code, valable ' + CODE_MIN + ' minutes.\n\n' + q.lien + '\n\nVilla Anjara-Soa', { name: 'Villa Anjara-Soa' }); } catch (e) {}
    }
    return { ok: true };
  }
  if (a === 'acces_creer') {
    if (!okMail_(email)) return { ok: false, erreur: 'email_invalide' };
    var nom2 = String(q.nom || '').replace(/[\r\n<>]/g, ' ').trim().slice(0, 60);
    if (nom2.length < 2) return { ok: false, erreur: 'nom_requis' };
    if (u && u.role === 'principal') return { ok: false, erreur: 'interdit' };
    if (u) { u.nom = nom2; u.role = role; setPerms_(u, role, q.perms); if (u.statut !== 'actif') u.statut = 'invité'; userSave_(u); updDevRole_(email, role); }
    else { u = { email: email, nom: nom2, role: role, statut: 'invité', at: new Date().toISOString(), rid: '', note: '' }; setPerms_(u, role, q.perms); userAdd_(u); u = userFind_(email); }
    return { ok: true, num: 'VA-' + ('000' + (userFind_(email).row - 1)).slice(-3) };
  }
  if (a === 'acces_envoyer') {
    if (!u || u.role === 'principal') return { ok: false, erreur: 'demande_introuvable' };
    if (!q.lien || !/^(https:\/\/|http:\/\/localhost)/.test(String(q.lien))) return { ok: false, erreur: 'lien_invalide' };
    try { envoyerAcces_(u, String(q.lien), q.pdf ? String(q.pdf) : '', String(q.villa || 'Villa Anjara-Soa')); } catch (e) { return { ok: false, erreur: 'mail_refuse: ' + e.message }; }
    return { ok: true };
  }
  if (a === 'acces_droits') {
    if (!u || u.role !== 'admin') return { ok: false, erreur: 'interdit' };
    setPerms_(u, 'admin', q.perms); userSave_(u); return { ok: true };
  }
  if (a === 'acces_role') {
    if (!u || u.role === 'principal') return { ok: false, erreur: 'interdit' };
    u.role = role; setPerms_(u, role, q.perms || (u.role === 'admin' ? permsOf_(u) : null)); userSave_(u); updDevRole_(email, role); return { ok: true };
  }
  if (a === 'acces_retirer') {
    if (!u || u.role === 'principal') return { ok: false, erreur: 'interdit' };
    u.statut = 'retiré'; userSave_(u);
    var s = sh_(V.dev), n2 = s.getLastRow();
    if (n2 > 1) {
      var rows = s.getRange(2, 1, n2 - 1, 6).getValues(), keep = rows.filter(function (r) { return norm_(r[1]) !== email; });
      s.getRange(2, 1, n2 - 1, 6).clearContent();
      if (keep.length) s.getRange(2, 1, keep.length, 6).setValues(keep);
    }
    return { ok: true };
  }
  return { ok: false, erreur: 'action_inconnue' };
}
function updDevRole_(email, role) {
  var s = sh_(V.dev), n = s.getLastRow(); if (n < 2) return;
  var rows = s.getRange(2, 1, n - 1, 6).getValues();
  rows.forEach(function (r, i) { if (norm_(r[1]) === email) s.getRange(i + 2, 3).setValue(role); });
}

function lire_() {
  var s = sh_(V.sync), n = s.getLastRow();
  return n > 1 ? s.getRange(2, 1, n - 1, 7).getValues() : [];
}
function ecrire_(data) {
  var s = sh_(V.sync), n = s.getLastRow();
  if (n > 1) s.getRange(2, 1, n - 1, 7).clearContent();
  if (data.length) s.getRange(2, 1, data.length, 7).setValues(data);
}
function numero_(yr) {
  var p = prop_(), k = 'no_' + yr, n = (+p.getProperty(k) || 0) + 1; p.setProperty(k, String(n)); return n;
}

function sync_(q, who) {
  var data = lire_(), seq = 0, idx = {}, now = Date.now(), dev = String((q.device && q.device.id) || '').slice(0, 8);
  data.forEach(function (r, i) { idx[r[1] + ':' + r[2]] = i; if (+r[0] > seq) seq = +r[0]; });
  var epoch = prop_().getProperty('epoch'); if (!epoch) { epoch = String(now); prop_().setProperty('epoch', epoch); }
  if (q.epoch && q.epoch !== epoch) return { ok: true, reset: true, epoch: epoch, now: now };
  var allowed = { bk: 1, blk: 1, log: 1 }, cfgLimite = false;
  if (who.role !== 'staff') {
    allowed.gone = 1;
    if (has_(who, 'money')) allowed.exp = 1;
    if (has_(who, 'set') || has_(who, 'msg')) allowed.cfg = 1;
    cfgLimite = !has_(who, 'set');
  }
  var nos = {}, touchedBk = false, dead = {};
  (q.push || []).forEach(function (p) {
    if (!allowed[p.t]) return;
    if (p.t === 'cfg' && cfgLimite && ['tpl', 'mailAuto', 'j1', 'j2'].indexOf(p.id) < 0) return;
    if (['bk', 'blk', 'exp', 'log', 'gone', 'cfg'].indexOf(p.t) < 0) return;
    var key = p.t + ':' + p.id, j = String(p.j), i = idx[key], m = +p.m || 0;
    if (p.t === 'bk') {
      var o = JSON.parse(j);
      if (!o.no) {
        var ex = i != null ? JSON.parse(data[i][4]) : null;
        o.no = ex && ex.no ? ex.no : numero_(o.yr || String(new Date().getFullYear()));
        nos[p.id] = o.no; j = JSON.stringify(o);
      }
      else { var pk = 'no_' + (o.yr || ''), pc = prop_(); if ((+pc.getProperty(pk) || 0) < +o.no) pc.setProperty(pk, String(+o.no)); }
      touchedBk = true;
    }
    if (i != null) {
      if (m < +data[i][3]) return;
      data[i] = [++seq, p.t, p.id, m, j, dev, now];
    } else { data.push([++seq, p.t, p.id, m, j, dev, now]); idx[key] = data.length - 1; }
    if (p.t === 'gone') { var g = JSON.parse(j), ti = idx[g.t + ':' + g.tid]; if (ti != null) dead[ti] = 1; }
  });
  if ((q.push || []).length) {
    data = data.filter(function (r, i) { return !dead[i]; });
    ecrire_(data);
    if (touchedBk) majReservations_(data);
  }
  var since = +q.seq || 0, rows = [], last = since, more = false;
  var sorted = data.filter(function (r) { return +r[0] > since; }).sort(function (a, b) { return a[0] - b[0]; });
  for (var k = 0; k < sorted.length; k++) {
    if (rows.length >= 200) { more = true; break; }
    last = +sorted[k][0];
    if (sorted[k][1] === 'exp' && !has_(who, 'money')) continue;
    rows.push({ t: sorted[k][1], id: sorted[k][2], m: +sorted[k][3], j: sorted[k][4], a: sorted[k][5] });
    last = +sorted[k][0];
  }
  if (!more) last = Math.max(seq, since);
  return { ok: true, now: now, epoch: epoch, seq: last, more: more, rows: rows, nos: nos, role: who.role, nom: who.nom, perms: who.perms, pend: who.vrole === 'principal' ? users_().filter(function (x) { return x.statut === 'attente' || x.nv === '1'; }).length : 0 };
}

function majReservations_(data) {
  var s = sh_(V.res), H = ['N°', 'Client', 'Téléphone', 'E-mail', 'Personnes', 'Arrivée', 'Départ', 'Nuits', 'Total (Ar)', 'Payé (Ar)', 'Reste (Ar)', 'Statut', 'Arrivé le', 'Parti le', 'Ménage fait'];
  var out = [];
  (data || []).forEach(function (r) {
    if (r[1] !== 'bk') return;
    var b; try { b = JSON.parse(r[4]); } catch (e) { return; }
    var paye = 0; (b.pays || []).forEach(function (p) { if (!p.x) paye += +p.a || 0; });
    var reste = Math.max(0, (+b.total || 0) - paye);
    var st = b.x ? 'Annulée' : (+b.total > 0 && reste === 0) ? 'Soldé' : paye > 0 ? 'Acompte reçu' : 'À payer';
    var f = function (t) { return t ? Utilities.formatDate(new Date(t), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : ''; };
    out.push(['VAH-' + (b.yr || '') + '-' + ('00000' + (b.no || 0)).slice(-5), b.name, b.tel || '', b.email || '', b.guests || '', b.in, b.out, b.nights, b.total, paye, reste, st, f(b.ci), f(b.co), f(b.cl)]);
  });
  out.sort(function (a, b) { return a[5] < b[5] ? 1 : -1; });
  s.clearContents();
  s.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#14233F').setFontColor('#FFFFFF');
  s.setFrozenRows(1);
  if (out.length) s.getRange(2, 1, out.length, H.length).setValues(out);
}

/* ---------- e-mails ---------- */
function mail_(q, who) {
  if (!has_(who, 'msg')) return { ok: false, erreur: 'interdit' };
  var to = String(q.to || '').trim();
  if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(to)) return { ok: false, erreur: 'email_invalide' };
  try {
    var o = { name: String(q.name || 'Villa Anjara-Soa').slice(0, 80) };
    if (q.reply && /^[^\s@]+@[^\s@]+$/.test(q.reply)) o.replyTo = q.reply;
    if (q.bcc) o.bcc = String(q.bcc);
    if (q.pdf && String(q.pdf).length < 8000000) o.attachments = [Utilities.newBlob(Utilities.base64Decode(String(q.pdf)), 'application/pdf', String(q.pdfname || 'Facture.pdf').replace(/[^\w.\- ]/g, '').slice(0, 80) || 'Facture.pdf')];
    MailApp.sendEmail(to, String(q.subject || '').slice(0, 200), String(q.body || '').slice(0, 8000), o);
    return { ok: true };
  } catch (e) { return { ok: false, erreur: 'quota_ou_refus: ' + e.message }; }
}

function auto_(q, who) {
  if (!has_(who, 'msg')) return { ok: false, erreur: 'interdit' };
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'envoiAuto') ScriptApp.deleteTrigger(t); });
  if (q.on) ScriptApp.newTrigger('envoiAuto').timeBased().everyDays(1).atHour(7).create();
  return { ok: true, on: !!q.on };
}

function dateFr_(s) { var p = String(s).split('-'), d = new Date(+p[0], +p[1] - 1, +p[2], 12); return JOURS[d.getDay()] + ' ' + d.getDate() + ' ' + MOIS[d.getMonth()] + ' ' + d.getFullYear(); }
function jour_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function ecart_(a, b) { var x = String(a).split('-'), y = String(b).split('-'); return Math.round((new Date(+y[0], +y[1] - 1, +y[2], 12) - new Date(+x[0], +x[1] - 1, +x[2], 12)) / 864e5); }
function ar_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ' ') + ' Ar'; }

function rendu_(txt, b, c) {
  var paye = 0; (b.pays || []).forEach(function (p) { if (!p.x) paye += +p.a || 0; });
  var reste = Math.max(0, (+b.total || 0) - paye);
  var v = {
    salut: b.name ? 'Bonjour ' + (prenom_(b.name) || b.name) : 'Bonjour', nom: b.name || '', villa: c.name || 'Villa Anjara-Soa', tel: c.tel || '', adresse: c.addr || '',
    arrivee: dateFr_(b.in), depart: dateFr_(b.out), nuits: b.nights + (b.nights > 1 ? ' nuits' : ' nuit'),
    heure_arrivee: b.cin || c.cin || '14:00', heure_depart: b.cout || c.cout || '11:00',
    total: ar_(b.total || 0), acompte: ar_((+b.total || 0) * (+c.dep || 50) / 100), reste: ar_(reste), conditions: c.policy || ''
  };
  return String(txt).replace(/\{(\w+)\}/g, function (m, k) { return v[k] != null ? v[k] : m; }).replace(/\n{3,}/g, '\n\n');
}

/* Envoi automatique quotidien (activé depuis l'app : Messages > Envoi automatique) */
function envoiAuto() {
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var data = lire_(), cfg = {}, tpl = {}, auto = false;
    data.forEach(function (r) { if (r[1] === 'cfg') { try { var o = JSON.parse(r[4]); cfg[o.id] = o.v; } catch (e) {} } });
    auto = !!cfg.mailAuto; tpl = cfg.tpl || {};
    if (!auto) return;
    var c = { hdr: cfg.hdr, name: cfg.name, tel: cfg.tel, addr: cfg.addr, cin: cfg.cin, cout: cfg.cout, dep: cfg.dep, policy: cfg.policy };
    var n1 = +cfg.j1 || 7, n2 = +cfg.j2 || 2, today = jour_(new Date()), now = Date.now(), seq = 0, env = 0;
    data.forEach(function (r) { if (+r[0] > seq) seq = +r[0]; });
    data.forEach(function (r, i) {
      if (r[1] !== 'bk') return;
      var b; try { b = JSON.parse(r[4]); } catch (e) { return; }
      if (b.x || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(b.email || '')) return;
      var s = b.snt || {}, dIn = ecart_(today, b.in), dOut = ecart_(b.out, today);
      var lead = b.cr ? ecart_(jour_(new Date(b.cr)), b.in) : 99;
      var due = [];
      if (!s.conf && b.cr && now - b.cr < 5 * 864e5 && dOut <= 0) due.push('conf');
      if (!s.j1 && dIn >= 0 && dIn <= n1 && lead > n1) due.push('j1');
      if (!s.j2 && dIn >= 0 && dIn <= n2 && lead > n2) due.push('j2');
      if (!s.bye && dOut >= 0 && dOut <= 7) due.push('bye');
      if (due.length > 1) due = due.slice(-1);
      due.forEach(function (k) {
        var t = tpl[k]; if (!t || !t.s || !t.b) return;
        try {
          var mo = { name: c.name || 'Villa Anjara-Soa' };
          try { mo.attachments = [facturePdf_(b, c)]; } catch (e2) {}
          MailApp.sendEmail(b.email, rendu_(t.s, b, c), rendu_(t.b, b, c), mo);
          b.snt = b.snt || {}; b.snt[k] = now; b.m = now; env++;
          data[i] = [++seq, 'bk', r[2], now, JSON.stringify(b), 'serveur', now];
        } catch (e) {}
      });
    });
    if (env) ecrire_(data);
  } finally { lock.releaseLock(); }
}

function envoyerAcces_(u, lien, pdf, villa) {
  var roleL = u.role === 'admin' ? 'Administrateur' : 'Responsable des réservations', num = 'VA-' + ('000' + (u.row - 1)).slice(-3);
  var html = '<div style="font-family:Arial,Helvetica,sans-serif;max-width:540px;margin:0 auto;color:#14233F">' +
    '<div style="background:#14233F;color:#fff;padding:30px 24px;border-radius:18px 18px 0 0;text-align:center"><div style="font-size:11px;letter-spacing:5px;opacity:.8">DIEGO-SUAREZ</div><div style="font-size:24px;letter-spacing:5px;margin-top:8px">' + esc_(villa).toUpperCase() + '</div><div style="height:2px;width:90px;background:#F2B83A;margin:14px auto 0"></div></div>' +
    '<div style="padding:26px 24px;background:#F4F7FB;border-radius:0 0 18px 18px;line-height:1.55"><p style="margin:0 0 12px;font-size:17px">Bonjour ' + esc_(u.nom) + ',</p>' +
    '<p style="margin:0 0 14px">Votre accès personnel à l\'application de gestion de la ' + esc_(villa) + ' est prêt. Vous trouverez en pièce jointe votre carte d\'accès.</p>' +
    '<table style="width:100%;border-collapse:collapse;background:#fff;border-radius:12px;margin:0 0 18px"><tr><td style="padding:10px 14px;color:#5B6B80;font-size:13px">Identifiant</td><td style="padding:10px 14px;font-weight:bold">' + esc_(u.email) + '</td></tr><tr><td style="padding:10px 14px;color:#5B6B80;font-size:13px;border-top:1px solid #E3E9F1">Profil</td><td style="padding:10px 14px;font-weight:bold;border-top:1px solid #E3E9F1">' + roleL + '</td></tr><tr><td style="padding:10px 14px;color:#5B6B80;font-size:13px;border-top:1px solid #E3E9F1">N° d\'accès</td><td style="padding:10px 14px;font-weight:bold;border-top:1px solid #E3E9F1">' + num + '</td></tr></table>' +
    '<p style="text-align:center;margin:0 0 18px"><a href="' + esc_(lien) + '" style="background:#F2B83A;color:#1A1405;padding:14px 26px;border-radius:12px;text-decoration:none;font-weight:bold;display:inline-block">Ouvrir l\'application</a></p>' +
    '<p style="margin:0 0 6px"><b>Pour vous connecter</b></p><ol style="margin:0 0 14px;padding-left:20px"><li>Ouvrez le lien ci-dessus.</li><li>Appuyez sur « Recevoir mon code » avec votre adresse e-mail.</li><li>Saisissez le code reçu par e-mail : il est valable ' + CODE_MIN + ' minutes et ne s\'utilise qu\'une seule fois.</li></ol>' +
    '<p style="margin:0;font-size:12px;color:#5B6B80">Ce message est personnel : ne le transférez pas.</p></div></div>';
  var texte = 'Bonjour ' + u.nom + ',\n\nVotre accès à l\'application de la ' + villa + ' est prêt.\nIdentifiant : ' + u.email + '\nProfil : ' + roleL + '\nN° d\'accès : ' + num + '\n\nOuvrez ce lien : ' + lien + '\nPuis demandez votre code avec votre adresse e-mail (valable ' + CODE_MIN + ' minutes, usage unique).\n\n' + villa;
  var o = { to: u.email, subject: 'Votre accès à la ' + villa, body: texte, htmlBody: html, name: villa };
  if (pdf && pdf.length < 8000000) o.attachments = [Utilities.newBlob(Utilities.base64Decode(pdf), 'application/pdf', 'Acces-Villa-Anjara-Soa.pdf')];
  MailApp.sendEmail(o);
}


/* ---------- PDF de la facture (joint aux envois automatiques) ---------- */
function facturePdf_(b, c) {
  var paye = 0; (b.pays || []).forEach(function (p) { if (!p.x) paye += +p.a || 0; });
  var tot = +b.total || 0, reste = Math.max(0, tot - paye), base = (+b.nights || 0) * (+b.ppn || 0);
  var ref = 'VAH-' + (b.yr || jour_(new Date()).slice(0, 4)) + '-' + (b.no ? ('00000' + b.no).slice(-5) : 'en attente');
  var st = b.x ? 'ANNULÉE' : (tot > 0 && paye >= tot) ? 'PAYÉE' : paye > 0 ? 'ACOMPTE REÇU' : 'À PAYER';
  var col = b.x ? '#5B6879' : (tot > 0 && paye >= tot) ? '#1E7B4F' : paye > 0 ? '#B85F12' : '#C2362F';
  function e(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  var h = '<html><body style="font-family:Arial,Helvetica,sans-serif;color:#0E1A2E;margin:0;font-size:13px">' +
    '<table width="100%" cellpadding="18" style="background:#14233F;color:#fff"' + (c.hdr && String(c.hdr).length < 60000 ? ' background="' + c.hdr + '"' : '') + '><tr><td><div style="font-size:24px;font-weight:bold">' + e(c.name || 'Villa Anjara-Soa') + '</div><div style="color:#c8d2e2;font-size:12px">' + e(c.addr) + '<br>' + e([c.tel, c.mail].filter(String).join(' · ')) + '</div></td>' +
    '<td align="right"><div style="font-size:11px;letter-spacing:2px;color:#c8d2e2">FACTURE</div><div style="font-size:20px;font-weight:bold">' + e(ref) + '</div></td></tr></table>' +
    '<div style="padding:22px 24px"><div style="display:inline-block;border:4px double ' + col + ';padding:8px 22px;font-weight:bold;font-size:20px;letter-spacing:3px;color:' + col + '">' + st + '</div>' +
    '<table width="100%" cellpadding="6" style="margin-top:18px"><tr style="color:#5B6879;font-size:10px;letter-spacing:2px"><td>FACTURÉ À</td><td>ARRIVÉE</td><td>DÉPART</td><td>SÉJOUR</td></tr><tr valign="top">' +
    '<td><b>' + e(b.name) + '</b><br>' + e(b.tel) + '<br>' + e(b.email) + '</td><td><b>' + e(dateFr_(b.in)) + '</b><br>dès ' + e(b.cin || c.cin) + '</td><td><b>' + e(dateFr_(b.out)) + '</b><br>avant ' + e(b.cout || c.cout) + '</td><td><b>' + b.nights + ' nuit' + (b.nights > 1 ? 's' : '') + '</b><br>' + (b.guests ? b.guests + ' pers.' : '') + '</td></tr></table>' +
    '<table width="100%" cellpadding="8" style="margin-top:18px;border-top:2px solid #14233F"><tr style="color:#5B6879;font-size:10px;letter-spacing:2px"><td>DÉSIGNATION</td><td>QUANTITÉ</td><td align="right">PRIX UNIT.</td><td align="right">MONTANT</td></tr>' +
    '<tr style="border-bottom:1px solid #D9DFE7"><td><b>Hébergement, maison entière</b></td><td>' + b.nights + ' nuit' + (b.nights > 1 ? 's' : '') + '</td><td align="right">' + ar_(b.ppn || 0) + '</td><td align="right">' + ar_(base) + '</td></tr>' +
    (b.pct > 0 ? '<tr><td>Réduction séjour (' + b.pct + ' %)</td><td></td><td></td><td align="right">− ' + ar_(base - tot) + '</td></tr>' : '') + '</table>' +
    '<table width="55%" align="right" cellpadding="8" style="margin-top:14px"><tr><td><b>Total</b></td><td align="right"><b>' + ar_(tot) + '</b></td></tr><tr style="color:#5B6879"><td>Déjà payé</td><td align="right">' + ar_(paye) + '</td></tr><tr style="background:#14233F;color:#fff"><td><b>Reste à payer</b></td><td align="right"><b>' + ar_(reste) + '</b></td></tr></table>' +
    '<div style="clear:both"></div>' + (c.policy ? '<div style="margin-top:30px;color:#5B6879;font-size:11px"><b>CONDITIONS</b><br>' + e(c.policy).replace(/\n/g, '<br>') + '</div>' : '') +
    '<div style="margin-top:34px;border-top:1px solid #D9DFE7;padding-top:10px"><b>Merci de votre confiance.</b> <span style="color:#5B6879">' + e(c.name) + '</span></div></div></body></html>';
  return Utilities.newBlob(h, 'text/html', 'f.html').getAs('application/pdf').setName('Facture-' + ref + '.pdf');
}


/* ---------- facture PDF déposée dans Drive, lien à glisser dans WhatsApp ou l'e-mail ---------- */
function pdfLien_(q, who) {
  if (!has_(who, 'msg')) return { ok: false, erreur: 'interdit' };
  if (!q.pdf || String(q.pdf).length > 8000000) return { ok: false, erreur: 'pdf_invalide' };
  var nom = String(q.pdfname || 'Facture.pdf').replace(/[^\w.\- ]/g, '').slice(0, 80) || 'Facture.pdf';
  try {
    var it = DriveApp.getFoldersByName('Factures Villa Anjara-Soa');
    var dos = it.hasNext() ? it.next() : DriveApp.createFolder('Factures Villa Anjara-Soa');
    var vieux = dos.getFilesByName(nom); while (vieux.hasNext()) vieux.next().setTrashed(true);
    var f = dos.createFile(Utilities.newBlob(Utilities.base64Decode(String(q.pdf)), 'application/pdf', nom));
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { ok: true, url: f.getUrl() };
  } catch (e) { return { ok: false, erreur: 'drive_refuse: ' + e.message }; }
}


/* ---------- WhatsApp Business (API officielle Meta) : le message et la facture PDF partent directement ---------- */
function waCfg_(q, who) {
  if (who.vrole !== 'principal') return { ok: false, erreur: 'interdit' };
  var p = prop_();
  if (q.effacer) { ['wa_token', 'wa_phone', 'wa_tpl'].forEach(function (k) { p.deleteProperty(k); }); return { ok: true, on: false }; }
  if (q.token) p.setProperty('wa_token', String(q.token).trim().slice(0, 600));
  if (q.phone) p.setProperty('wa_phone', String(q.phone).replace(/\D/g, '').slice(0, 30));
  if (q.tpl !== undefined) p.setProperty('wa_tpl', String(q.tpl).trim().replace(/[^\w]/g, '').slice(0, 80));
  return { ok: true, on: !!(p.getProperty('wa_token') && p.getProperty('wa_phone')), tpl: p.getProperty('wa_tpl') || '', phone: p.getProperty('wa_phone') || '' };
}
function waPost_(url, tok, payload, brut) {
  var o = { method: 'post', headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true };
  if (brut) o.payload = payload; else { o.contentType = 'application/json'; o.payload = JSON.stringify(payload); }
  var r = UrlFetchApp.fetch(url, o), j = {};
  try { j = JSON.parse(r.getContentText()); } catch (e) {}
  return { code: r.getResponseCode(), j: j };
}
function waEnvoi_(q, who) {
  if (!has_(who, 'msg')) return { ok: false, erreur: 'interdit' };
  var p = prop_(), tok = p.getProperty('wa_token'), ph = p.getProperty('wa_phone'), tpl = p.getProperty('wa_tpl');
  if (!tok || !ph) return { ok: false, erreur: 'wa_non_configure' };
  var to = String(q.to || '').replace(/\D/g, '');
  if (to.length < 8 || to.length > 15) return { ok: false, erreur: 'numero_invalide' };
  if (!limite_('wa_' + who.email, 60, 3600)) return { ok: false, erreur: 'trop_essais' };
  var base = 'https://graph.facebook.com/v21.0/' + ph, text = String(q.text || '').slice(0, 3800);
  var nom = String(q.pdfname || 'Facture.pdf').replace(/[^\w.\- ]/g, '').slice(0, 80) || 'Facture.pdf', mid = null;
  try {
    if (q.pdf && String(q.pdf).length < 8000000) {
      var m = waPost_(base + '/media', tok, { messaging_product: 'whatsapp', type: 'application/pdf', file: Utilities.newBlob(Utilities.base64Decode(String(q.pdf)), 'application/pdf', nom) }, true);
      if (!m.j.id) return { ok: false, erreur: 'wa_media: ' + ((m.j.error && m.j.error.message) || m.code) };
      mid = m.j.id;
    }
    var libre;
    if (mid) {
      var doc = { messaging_product: 'whatsapp', to: to, type: 'document', document: { id: mid, filename: nom } };
      if (text.length <= 1000) doc.document.caption = text;
      else { var t0 = waPost_(base + '/messages', tok, { messaging_product: 'whatsapp', to: to, type: 'text', text: { body: text } }); if (t0.code >= 300) libre = t0; }
      libre = libre || waPost_(base + '/messages', tok, doc);
    } else libre = waPost_(base + '/messages', tok, { messaging_product: 'whatsapp', to: to, type: 'text', text: { body: text } });
    if (libre.code < 300 && libre.j.messages) return { ok: true, mode: 'libre' };
    var ec = libre.j.error && libre.j.error.code;
    if ((ec === 131047 || ec === 131026 || ec === 470) && tpl) {
      var comps = [];
      if (mid) comps.push({ type: 'header', parameters: [{ type: 'document', document: { id: mid, filename: nom } }] });
      var vars = (q.vars || []).slice(0, 8).map(function (v) { return { type: 'text', text: String(v).slice(0, 200) || '-' }; });
      if (vars.length) comps.push({ type: 'body', parameters: vars });
      var t = waPost_(base + '/messages', tok, { messaging_product: 'whatsapp', to: to, type: 'template', template: { name: tpl, language: { code: 'fr' }, components: comps } });
      if (t.code < 300 && t.j.messages) return { ok: true, mode: 'modele' };
      return { ok: false, erreur: 'wa_modele: ' + ((t.j.error && t.j.error.message) || t.code) };
    }
    if (ec === 131047 || ec === 131026) return { ok: false, erreur: 'wa_fenetre_fermee' };
    return { ok: false, erreur: 'wa_refus: ' + ((libre.j.error && libre.j.error.message) || libre.code) };
  } catch (e) { return { ok: false, erreur: 'wa_erreur: ' + e.message }; }
}

function prenom_(n) {
  var t = String(n || '').trim();
  if (/^(famille|fam\.?|m\.|mme|mr|monsieur|madame|mlle)\s/i.test(t)) return t;
  var w = t.split(/\s+/), m = w.filter(function (x) { return x !== x.toUpperCase() || x.length < 2; });
  return w.length > 1 && m[0] ? m[0] : t;
}
