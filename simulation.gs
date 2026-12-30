// ==========================================
// PARAMÈTRES — VOIR LE CRM COMME UN AUTRE PROFIL (compte maître uniquement)
// ==========================================
// Ouvre une session de consultation d'une heure avec l'identité et les droits du profil choisi :
// les contrôles d'accès du serveur sont donc exactement ceux que rencontre cette personne.
// La session n'existe que dans le cache (jamais dans l'onglet Sessions), n'autorise que des lectures,
// ne donne accès ni aux messages privés ni aux conversations de l'assistant, et n'écrit rien au nom du membre.
var __SIMU__ = false;
var SIMU_DUREE = 3600;
var SIMU_LECTURE = /^(get|check|list|preview|count|search)|^(gedListFolder|gedGetDroits|gedGetStudentDocs|gedGetSubfolder|campagneFiltresOptions|itineraireCabinets|fpInventaire|fpEtudiants)$/;
var SIMU_INTERDIT = /^(getMessagerie|getPresence|getMdpMembre)$/;   // messages privés, présence en ligne
var SIMU_OPS = { cv: ["moi", "charger"], exsim: ["ref", "suivi", "liste", "get"], pilotage: ["etat", "groupesWs", "membresGroupe"], comptesEtudiant: ["etat"], workspaceComptes: ["apercu"], assistant: ["etat"] };

// "" = lecture autorisée ; sinon le message à afficher. Tout ce qui n'est pas reconnu comme une lecture est refusé.
function _simuRefus_(action, p) {
  var op = String((p && (p.op || p.operation)) || ""), non = "Simulation de profil : consultation seulement, rien n'a été enregistré.";
  if (SIMU_INTERDIT.test(action)) return "Simulation de profil : la messagerie et la présence en ligne restent privées.";
  if (SIMU_OPS[action]) return SIMU_OPS[action].indexOf(op) !== -1 ? "" : non;
  if (!SIMU_LECTURE.test(action)) return non;
  return op && DROITS_RX_ECRITURE.test(op) ? non : "";
}

function handleSimuler_(p, ss) {
  var sess = _paramIsMaster_(ss, p);
  if (!sess || sess.simule) return createJsonResponse_({ success: false, message: "Réservé au compte maître." });
  try {
    if (p.op === "chercher") {   // étudiants par nom, prénom ou identifiant
      var q = _paramNorm_(p.q).replace(/\s+/g, " "), l = []; if (q.length < 2) return createJsonResponse_({ success: true, data: [] });
      var d = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
      for (var i = 1; i < d.length && l.length < 15; i++) {
        var id = String(d[i][0] || "").trim(); if (!id) continue;
        if (_paramNorm_(d[i][3] + " " + d[i][2] + " " + d[i][3] + " " + id).replace(/\s+/g, " ").indexOf(q) !== -1) l.push({ id: id, nom: (d[i][3] + " " + d[i][2]).trim(), classe: String(d[i][14] || ""), ferme: !!_etuMotifRefus_(d[i]) });
      }
      return createJsonResponse_({ success: true, data: l });
    }
    var ref = String(p.ref || "").trim(), s = null;
    if (p.type === "etudiant") {
      var e = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues().filter(function (r) { return ref && String(r[0]).trim() === ref; })[0];
      if (!e) return createJsonResponse_({ success: false, message: "Étudiant introuvable." });
      if (_etuMotifRefus_(e)) return createJsonResponse_({ success: false, message: "Son espace étudiant est fermé (" + _etuMotifRefus_(e) + ") : cette personne ne peut pas se connecter." });
      s = { ref: ref, email: String(e[4] || ""), nom: (e[3] + " " + e[2]).trim(), role: "Etudiant", vieScRole: "" };
    } else {
      var P = _paramPersonnel_(ss), m = null;
      for (var j = 1; j < P.data.length; j++) if (ref && String(P.data[j][0]).trim() === ref) m = _paramMembre_(P.data[j], P.idx, "Europe/Paris");
      if (!m) return createJsonResponse_({ success: false, message: "Membre introuvable." });
      if (m.revoque) return createJsonResponse_({ success: false, message: "Accès révoqué : ce membre ne peut pas se connecter." });
      if (PARAM_MASTER_EMAILS.indexOf(m.email.trim().toLowerCase()) !== -1) return createJsonResponse_({ success: false, message: "C'est votre propre compte." });
      s = { ref: m.ref, email: m.email.trim().toLowerCase(), nom: (m.prenom + " " + m.nom).trim(), role: m.role, vieScRole: m.vieScRole.trim() };
    }
    s.simule = String(sess.email || "");
    var jeton = "SIMU-" + Utilities.getUuid();
    CacheService.getScriptCache().put("sess_v1_" + jeton, JSON.stringify(s), SIMU_DUREE);
    logAction_(sess.nom || sess.email, sess.role, "Consultation", "Paramètres — Voir comme", ref, "Simulation du profil de " + s.nom + " (lecture seule, 1 h)");
    return createJsonResponse_({ success: true, user: { role: s.role, nom: s.nom, ref: s.ref, email: s.email, vieScRole: s.vieScRole, sessionToken: jeton } });
  } catch (x) { return createJsonResponse_({ success: false, message: String(x.message || x) }); }
}
