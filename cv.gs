/* ═══════════ CV HECG intégré au CRM (18/12/2026) ═══════════
   Remplace l'application CV autonome (ancien Apps Script + feuille « User ») : mêmes identifiants que le CRM
   (jeton de session), mêmes dossiers Drive centralisés (brouillons / finaux).
   - Étudiant : uniquement SES CV (fichier etu_<réf>.json) ; reprise automatique de son ancien fichier (nom de famille).
   - Équipe : ses CV (perso_<réf>.json) + consultation de tous les CV (étudiants et équipe).
   - « Mettre dans mon dossier » : le PDF devient le CV du dossier étudiant (colonne G, comme le dépôt de CV).
   - « Envoyer pour validation » : mail à polepedagogique@hecg.fr et communication@hecg.fr, PDF joint.
   Toutes les actions sont tracées (logAction_, catégorie « CV HECG — … »). */

var CV_DOSSIER_BROUILLONS = "1FYntYgAef6TAaN4DA3i4t7wk4dlHHhR7";
var CV_DOSSIER_FINAL      = "1WWCs6isHpUmOQ3YLlvsn0dQFIIeVwOP_";
var CV_VALIDATEURS        = ["polepedagogique@hecg.fr", "communication@hecg.fr"];

function _cvDossier_(type) { return DriveApp.getFolderById(type === "final" ? CV_DOSSIER_FINAL : CV_DOSSIER_BROUILLONS); }
function _cvSain_(s) {
  return String(s || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "")
    .replace(/[^a-z0-9_\-]/g, "_").replace(/_+/g, "_").replace(/^_|_$/g, "");
}
function _cvEstEtudiant_(p) { return String(p.roleAuteurValide || "") === "Etudiant"; }
function _cvCle_(p) { return (_cvEstEtudiant_(p) ? "etu_" : "perso_") + _cvSain_(p.refAuteur); }
function _cvLireFichier_(type, nomFichier) {
  var it = _cvDossier_(type).getFilesByName(nomFichier);
  if (!it.hasNext()) return null;
  try { var v = JSON.parse(it.next().getBlob().getDataAsString()); return Array.isArray(v) ? v : []; } catch (e) { return []; }
}
// Identité CRM de l'auteur : { nom, prenom, mailPerso, mailHecg }
function _cvIdentite_(ss, p) {
  var ref = String(p.refAuteur || "").trim(), out = { nom: "", prenom: "", mailPerso: "", mailHecg: "" };
  if (_cvEstEtudiant_(p)) {
    var d = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    for (var i = 1; i < d.length; i++) if (String(d[i][0]).trim() === ref) {
      out = { nom: String(d[i][2] || "").trim(), prenom: String(d[i][3] || "").trim(), mailPerso: String(d[i][4] || "").trim(), mailHecg: String(d[i][26] || "").trim(), ligne: i + 1 };
      break;
    }
  } else {
    var dp = getPersonnelDataCached_(ss);
    for (var j = 1; j < dp.length; j++) if (String(dp[j][0]).trim() === ref) { out = { nom: String(dp[j][1] || "").trim(), prenom: String(dp[j][2] || "").trim(), mailHecg: String(dp[j][6] || "").trim(), mailPerso: "" }; break; }
  }
  return out;
}

function handleCv_(p, ss) {
  var op = String(p.op || "");
  try {
    if (!p.refAuteur) return createJsonResponse_({ success: false, message: "Session invalide." });
    var moi = _cvIdentite_(ss, p), qui = (moi.prenom + " " + moi.nom).trim() || p.nomAuteur || p.refAuteur;

    if (op === "moi") return createJsonResponse_({ success: true, nom: moi.nom, prenom: moi.prenom, type: _cvEstEtudiant_(p) ? "Etudiant" : "Personnel" });

    if (op === "charger") {   // { type: drafts|final } → mes CV
      var type = p.type === "final" ? "final" : "drafts";
      var liste = _cvLireFichier_(type, _cvCle_(p) + ".json");
      var repris = false;
      if (liste === null) {   // reprise de l'ancienne application (fichier au nom de famille)
        var ancien = _cvLireFichier_(type, _cvSain_(moi.nom) + ".json") || [];
        if (_cvEstEtudiant_(p)) {   // un ancien fichier pouvait mêler des homonymes : on ne garde que ses propres CV
          var pr = _cvSain_(moi.prenom);
          ancien = ancien.filter(function (c) { var dd = (c && c.data) || {}; return !dd.prenom || _cvSain_(dd.prenom) === pr; });
        }
        liste = ancien; repris = ancien.length > 0;
      }
      return createJsonResponse_({ success: true, list: liste, repris: repris });
    }

    if (op === "enregistrer") {   // { type, list }
      var t = p.type === "final" ? "final" : "drafts", l = Array.isArray(p.list) ? p.list : [];
      var json = JSON.stringify(l);
      if (json.length > 8 * 1024 * 1024) return createJsonResponse_({ success: false, message: "Historique de CV trop volumineux (photos) : supprimez d'anciens CV." });
      var dos = _cvDossier_(t), nomF = _cvCle_(p) + ".json", ex = dos.getFilesByName(nomF);
      if (ex.hasNext()) { var f = ex.next(); f.setContent(json); while (ex.hasNext()) ex.next().setTrashed(true); }
      else dos.createFile(nomF, json, MimeType.PLAIN_TEXT);
      logAction_(qui, p.roleAuteurValide, "Modification", "CV HECG — " + (t === "final" ? "CV finalisé" : "Brouillon"), p.refAuteur, (t === "final" ? "CV finalisé enregistré" : "Brouillon de CV enregistré") + " (" + l.length + " CV dans l'historique)");
      return createJsonResponse_({ success: true });
    }

    if (op === "pdf") {   // { type, base64, nomFichier } → copie PDF centralisée
      if (!p.base64) return createJsonResponse_({ success: false, message: "PDF manquant." });
      var tp = p.type === "final" ? "final" : "drafts", dp2 = _cvDossier_(tp);
      var nomPdf = (_cvSain_(p.nomFichier) || _cvCle_(p)) + ".pdf", ex2 = dp2.getFilesByName(nomPdf);
      while (ex2.hasNext()) ex2.next().setTrashed(true);
      var fpdf = dp2.createFile(Utilities.newBlob(Utilities.base64Decode(p.base64), MimeType.PDF, nomPdf));
      return createJsonResponse_({ success: true, url: fpdf.getUrl() });
    }

    if (op === "tous") {   // équipe : tous les CV (étudiants + équipe)
      if (_cvEstEtudiant_(p)) return createJsonResponse_({ success: false, message: "Réservé à l'équipe." });
      var typeT = p.type === "drafts" ? "drafts" : "final", noms = {};
      getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues().forEach(function (r, i) { if (i && r[0]) noms["etu_" + _cvSain_(r[0])] = (String(r[2] || "") + " " + String(r[3] || "")).trim() + " (étudiant)"; });
      getPersonnelDataCached_(ss).forEach(function (r, i) { if (i && r[0]) noms["perso_" + _cvSain_(r[0])] = (String(r[1] || "") + " " + String(r[2] || "")).trim() + " (équipe)"; });
      var res = [], it = _cvDossier_(typeT).getFiles();
      while (it.hasNext()) {
        var fi = it.next(), n = fi.getName();
        if (!/\.json$/.test(n)) continue;
        try { var c = JSON.parse(fi.getBlob().getDataAsString()); if (Array.isArray(c) && c.length) res.push({ cle: n.replace(/\.json$/, ""), student: (noms[n.replace(/\.json$/, "")] || n.replace(/\.json$/, "").toUpperCase()), cvs: c }); } catch (eJ) {}
      }
      res.sort(function (a, b) { return a.student.localeCompare(b.student, "fr"); });
      logAction_(qui, p.roleAuteurValide, "Consultation", "CV HECG — Tous les CV", "", "Liste de tous les CV " + (typeT === "final" ? "finalisés" : "brouillons") + " consultée (" + res.length + " personne(s))");
      return createJsonResponse_({ success: true, all: res });
    }

    if (op === "versDossier") {   // étudiant : le PDF devient le CV de son dossier
      if (!_cvEstEtudiant_(p)) return createJsonResponse_({ success: false, message: "Réservé à l'espace étudiant." });
      if (!p.base64) return createJsonResponse_({ success: false, message: "PDF manquant." });
      var nomD = "CV_" + _cvSain_(moi.nom) + "_" + _cvSain_(moi.prenom) + "_" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd") + ".pdf";
      var fd = DriveApp.getFolderById(FOLDER_ID_CV).createFile(Utilities.newBlob(Utilities.base64Decode(p.base64), MimeType.PDF, nomD));
      fd.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      if (moi.ligne) getSheetSafe_(ss, "ETUDIANTS").getRange(moi.ligne, 7).setValue(fd.getUrl());
      _invalidateStudentDetailsCache_(String(p.refAuteur));
      logAction_(qui, "Etudiant", "Création", "CV HECG — Dossier étudiant", p.refAuteur, "CV créé avec l'outil CV HECG déposé dans le dossier : " + nomD);
      return createJsonResponse_({ success: true, url: fd.getUrl() });
    }

    if (op === "validation") {   // envoi du CV pour validation (pôle pédagogique + communication)
      if (!p.base64) return createJsonResponse_({ success: false, message: "PDF manquant." });
      var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy 'à' HH:mm");
      var mailRetour = moi.mailHecg || moi.mailPerso || p.emailAuteur || "";
      var classe = "";
      if (_cvEstEtudiant_(p) && moi.ligne) classe = String(getSheetSafe_(ss, "ETUDIANTS").getRange(moi.ligne, 15).getValue() || "");
      var mot = String(p.message || "").trim().slice(0, 1500);
      var esc = function (s) { return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); };
      var html = '<div style="font-family:Segoe UI,Arial,sans-serif;background:#f5f7fb;padding:24px"><div style="max-width:560px;margin:0 auto;background:#fff;border-radius:14px;border:1px solid #e6ebf2;overflow:hidden">'
        + '<div style="background:#1A4E8A;color:#fff;padding:16px 22px;font-size:17px;font-weight:700">CV à valider — ' + esc(qui) + '</div>'
        + '<div style="padding:20px 22px;color:#334155;font-size:14px;line-height:1.6">Bonjour,<br><br>'
        + '<b>' + esc(qui) + '</b>' + (classe ? ' (' + esc(classe) + ')' : '') + ' a terminé son CV avec l\'outil CV HECG et le soumet à votre validation. Le CV est joint à ce message en PDF.<br><br>'
        + (mot ? '<div style="background:#f5f8fc;border-left:4px solid #F26522;border-radius:8px;padding:10px 14px;margin:0 0 14px">' + esc(mot).replace(/\n/g, "<br>") + '</div>' : '')
        + '<b>Pour répondre</b> : répondez simplement à ce mail (réponse adressée à ' + esc(mailRetour || "l'étudiant") + ').<br>'
        + 'Points à vérifier : orthographe, mise en page sur une page, coordonnées à jour, cohérence avec le projet d\'alternance.</div>'
        + '<div style="padding:10px 22px 18px;color:#94a3b8;font-size:12px">Envoyé le ' + date + ' depuis le CRM HECG (outil CV).</div></div></div>';
      var opts = { to: CV_VALIDATEURS.join(","), subject: "[CV à valider] " + qui + (classe ? " — " + classe : ""), htmlBody: html, name: "CRM HECG — CV",
        attachments: [Utilities.newBlob(Utilities.base64Decode(p.base64), MimeType.PDF, "CV_" + _cvSain_(moi.nom) + "_" + _cvSain_(moi.prenom) + ".pdf")] };
      if (mailRetour) { opts.replyTo = mailRetour; opts.cc = mailRetour; }
      MailApp.sendEmail(opts);
      logAction_(qui, p.roleAuteurValide, "Action", "CV HECG — Envoi pour validation", p.refAuteur, "CV envoyé pour validation à " + CV_VALIDATEURS.join(", ") + (mailRetour ? " (copie et réponse : " + mailRetour + ")" : ""));
      return createJsonResponse_({ success: true, destinataires: CV_VALIDATEURS });
    }

    return createJsonResponse_({ success: false, message: "Opération CV inconnue : " + op });
  } catch (e) {
    var m = String(e.message || e);
    if (/not found|introuvable|No item with the given ID|Access denied|autorisation/i.test(m)) m = "Dossier Drive des CV inaccessible au CRM (" + m + "). Partagez les dossiers CV (brouillons et finaux) avec le compte qui exécute le CRM.";
    return createJsonResponse_({ success: false, message: m });
  }
}
