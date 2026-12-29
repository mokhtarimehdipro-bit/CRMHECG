// ==========================================
// SÉCURITÉ — nettoyage des données entrantes (audit du 28/12/2026)
// ==========================================
// _sansFormule_  : une valeur saisie ne peut plus devenir une formule de tableur (apostrophe = texte, invisible à l'écran).
// _sansBalises_  : une valeur venue de l'extérieur (sans compte, étudiant, annonce, mail) ne peut plus contenir de balise HTML.
var SEC_FORMULE_RE = /^[+\-@].*(\b(IMPORT\w*|HYPERLINK|IMAGE|QUERY|INDIRECT|\w?LOOKUP|INDEX|FILTER|OFFSET|GOOGLE\w*|ARRAY\w*|\w*JOIN|CONCAT\w*)\s*\(|\w!\$?[A-Z])/i;
function _secTexteFormule_(v) { return /^\s*=/.test(v) || SEC_FORMULE_RE.test(v) ? "'" + v : v; }
function _secParcours_(v, f, exclus, niveau) {
  if (typeof v === "string") return f(v);
  if (!v || typeof v !== "object" || v instanceof Date || niveau > 12) return v;
  if (Array.isArray(v)) { for (var i = 0; i < v.length; i++) v[i] = _secParcours_(v[i], f, exclus, niveau + 1); return v; }
  Object.keys(v).forEach(function (k) { if (!exclus || !exclus.test(k)) v[k] = _secParcours_(v[k], f, exclus, niveau + 1); });
  return v;
}
function _sansFormule_(v) { return _secParcours_(v, _secTexteFormule_, null, 0); }
function _sansBalises_(v) { return _secParcours_(v, function (s) { return s.replace(/</g, "‹").replace(/>/g, "›"); }, SEC_EXCLUS_RE, 0); }
var SEC_EXCLUS_RE = /^(password|mdp|sessionToken|base64\w*|dataUrl|photo|action)$/i;

// Appelée par le routeur sur les paramètres reçus (params et p)
function _secEntrees_(o, action, externe) {
  if (action === "login") return;
  if (externe) _secParcours_(o, function (s) { return s.replace(/</g, "‹").replace(/>/g, "›"); }, SEC_EXCLUS_RE, 0);
  _secParcours_(o, _secTexteFormule_, /^(sessionToken|base64\w*|dataUrl|action)$/i, 0);
}
// L'identité affichée dans l'Historique et le carnet vient de la session, jamais de la page
function _secIdentite_(o, session, action) {
  var connus = [session.nom, session.email, session.ref].map(function (x) { return String(x || "").trim().toLowerCase(); }).filter(String);
  if (o.idAuteur !== undefined && connus.indexOf(String(o.idAuteur).trim().toLowerCase()) === -1) o.idAuteur = session.nom || session.email || session.ref;
  if (o.roleAuteur !== undefined && [String(session.role || ""), String(session.vieScRole || "")].indexOf(String(o.roleAuteur)) === -1) o.roleAuteur = session.role || "";
  if (["getTropheeData", "markTropheesVus", "saveTropheePrefs"].indexOf(action) !== -1) { o.emailUser = session.email; o.nomUser = session.nom; }
  if (session.role === "Etudiant") {
    o.idAuteur = session.nom || session.ref; o.roleAuteur = "Etudiant"; o.isStudentNote = true;
    if (action === "uploadCV") o.userId = String(session.ref || "");
  }
}

// ── Connexion : 10 échecs en 15 minutes sur un même identifiant → pause de 15 minutes
function _loginCle_(id) { return "loginko_" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(id || "").trim().toLowerCase())); }
function _loginBloque_(id) { try { return +(CacheService.getScriptCache().get(_loginCle_(id)) || 0) >= 10; } catch (e) { return false; } }
function _loginEchec_(id) {
  try {
    var c = CacheService.getScriptCache(), k = _loginCle_(id), n = +(c.get(k) || 0) + 1; c.put(k, String(n), 900);
    if (n === 10) logAction_("Système", "Auto", "Action", "Sécurité — Connexion", String(id).replace(/[<>=]/g, "").slice(0, 60), "10 mots de passe erronés : connexion suspendue 15 minutes pour cet identifiant");
  } catch (e) {}
}
function _loginOk_(id) { try { CacheService.getScriptCache().remove(_loginCle_(id)); } catch (e) {} }

// Retire les mots de passe d'un objet avant envoi (assistant IA)
function _sansMotDePasse_(v) {
  if (Array.isArray(v)) { v.forEach(_sansMotDePasse_); return v; }
  if (v && typeof v === "object") Object.keys(v).forEach(function (k) { if (/^(mdp|password|motdepasse)/i.test(k)) delete v[k]; else _sansMotDePasse_(v[k]); });
  return v;
}
