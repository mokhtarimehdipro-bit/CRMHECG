/* ═══════════ ASSISTANT IA du CRM (18/12/2026) ═══════════
   Agent conversationnel pour l'équipe : répond aux questions sur le CRM et exécute des tâches simples
   via des outils. API Anthropic (Messages API, appel HTTP — pas de SDK en Apps Script), modèle claude-haiku-5-5 (Haiku : faible coût).
   - Clé API : propriété de script ANTHROPIC_API_KEY, saisie dans Paramètres (compte maître) — jamais renvoyée.
   - Quota mensuel de jetons par membre (ASSIST_QUOTAS, défaut ASSIST_QUOTA_DEFAUT) ; conso dans la feuille ASSISTANT_CONSO.
   - Chaque question, chaque outil appelé et chaque écriture est tracé dans l'Historique (logAction_ « Assistant IA — … »).
   - Les outils passent par doPostInner_ avec le jeton de session de l'utilisateur : mêmes contrôles de droits
     (console des droits, rôle) que s'il cliquait lui-même. Réservé à l'équipe (jamais aux étudiants). */

var ASSIST_MODELE = "claude-haiku-5-5";   // Haiku : coût ~50x inférieur à Opus (choix de la direction, 18/12/2026)
// Moteur au choix (Paramètres, compte maître) : "anthropic" (Claude Haiku, payant à l'usage) ou "gemini" (Google, offre gratuite).
// Gemini : clé GEMINI_API_KEY (aistudio.google.com), modèle GEMINI_MODELE (défaut : alias « gemini-flash-latest »).
var ASSIST_GEMINI_DEFAUT = "gemini-flash-latest";
// Mistral : clé MISTRAL_API_KEY (console.mistral.ai, offre gratuite « Experiment »), modèle MISTRAL_MODELE (défaut mistral-small-latest).
var ASSIST_MISTRAL_DEFAUT = "mistral-small-latest";
function _assistFournisseur_(props) { var f = props.getProperty("ASSIST_FOURNISSEUR"); return f === "gemini" || f === "mistral" ? f : "anthropic"; }
function _assistCleActive_(props) { var f = _assistFournisseur_(props); return props.getProperty(f === "gemini" ? "GEMINI_API_KEY" : f === "mistral" ? "MISTRAL_API_KEY" : "ANTHROPIC_API_KEY") || ""; }
function _assistModele_(props) { var f = _assistFournisseur_(props); return f === "gemini" ? (props.getProperty("GEMINI_MODELE") || ASSIST_GEMINI_DEFAUT) : f === "mistral" ? (props.getProperty("MISTRAL_MODELE") || ASSIST_MISTRAL_DEFAUT) : ASSIST_MODELE; }
var ASSIST_NOMS_MOTEURS = { anthropic: "Anthropic Claude Haiku", gemini: "Google Gemini", mistral: "Mistral AI" };
var ASSIST_QUOTA_DEFAUT = 300000;          // jetons / mois / membre
var ASSIST_MAX_TOURS = 8;                  // appels d'outils max par question
var ASSIST_FEUILLE = "ASSISTANT_CONSO", ASSIST_H = ["Mois", "Réf", "Nom", "Jetons entrée", "Jetons sortie", "Questions", "Dernière utilisation"];

var ASSIST_SYSTEME = [
  "Tu es l'assistant IA du CRM de HECG (Hautes Études de Comptabilité et de Gestion, école en alternance à Marseille et Aix-en-Provence : BTS CG, DCG, DSCG, Bachelor).",
  "Tu aides les membres de l'équipe (commerciaux, pédagogie, vie scolaire, direction) : retrouver un étudiant, une entreprise, une offre, une alerte ou une tâche, résumer un dossier, rédiger un mail, exporter une liste en fichier téléchargeable, et faire des actions simples dans le CRM.",
  "Règles :",
  "- Réponds en français, de façon brève et concrète. Utilise des listes courtes quand il y a plusieurs éléments.",
  "- Pour toute donnée du CRM, utilise les outils : n'invente jamais un nom, un chiffre, une date ou un identifiant. Si un outil ne renvoie rien, dis-le.",
  "- Les outils d'écriture (ajouter une note, programmer une alerte, noter un échange entreprise) ne s'utilisent que si l'utilisateur te l'a demandé explicitement dans son message. Récapitule ensuite ce que tu as écrit.",
  "- Si un outil refuse l'accès, explique que le droit manque et propose de contacter m.mokhtari@hecg.fr.",
  "- Les données sont personnelles (étudiants, contacts) : ne les recopie que si c'est utile à la demande.",
  "- Les identifiants : étudiants = colonne id (ex. ETU-…), entreprises = id (ex. ENT_…). Cherche d'abord par nom pour obtenir l'id."
].join("\n");

var ASSIST_OUTILS = [
  { name: "chercher_etudiants", description: "Cherche des étudiants par nom, prénom, classe, campus, statut, entreprise ou mail (texte libre, sans accents requis). Renvoie au plus 40 fiches résumées avec leur id.",
    input_schema: { type: "object", properties: { recherche: { type: "string", description: "Texte à chercher (ex. « Dupont », « BTS CG 1 Aix », « sans alternance »)" }, sans_alternance: { type: "boolean", description: "true pour ne garder que les étudiants sans alternance" } }, required: ["recherche"], additionalProperties: false } },
  { name: "exporter_etudiants", description: "Exporte en fichier (CSV, s'ouvre dans Excel) la liste COMPLÈTE des étudiants correspondant aux critères, sans limite de nombre. À utiliser dès que l'utilisateur demande une liste, un export ou un fichier. Classes codées par ex. DSCG1A, DSCG2, AIX_DSCG1 ; campus : Marseille ou Aix-en-Provence. Par défaut seulement les INSCRIT.",
    input_schema: { type: "object", properties: {
      recherche: { type: "string", description: "Mots devant tous apparaître (classe, nom…), ex. « dscg ». Vide = tous." },
      campus: { type: "array", items: { type: "string", enum: ["Marseille", "Aix-en-Provence"] }, description: "Vide = les deux campus" },
      typologies: { type: "array", items: { type: "string", enum: ["INSCRIT", "PRÉINSCRIT", "PROSPECT", "SORTIE", "SORTIE ALUMNI"] }, description: "Défaut : INSCRIT" },
      sans_alternance: { type: "boolean" },
      titre: { type: "string", description: "Nom court du fichier, ex. « DSCG Aix et Marseille »" } }, required: ["recherche"], additionalProperties: false } },
  { name: "dossier_etudiant", description: "Dossier complet d'un étudiant (fiche, carnet de route, offres partagées, alternance) à partir de son id.",
    input_schema: { type: "object", properties: { id: { type: "string" } }, required: ["id"], additionalProperties: false } },
  { name: "chercher_entreprises", description: "Cherche des entreprises partenaires par nom, ville ou contact. Renvoie au plus 30 entreprises avec id, ville, contacts, alternants.",
    input_schema: { type: "object", properties: { recherche: { type: "string" } }, required: ["recherche"], additionalProperties: false } },
  { name: "dossier_entreprise", description: "Fiche détaillée d'une entreprise (contacts, alternants, historique des échanges) à partir de son id.",
    input_schema: { type: "object", properties: { id: { type: "string" } }, required: ["id"], additionalProperties: false } },
  { name: "chercher_offres", description: "Cherche des offres d'alternance par mot-clé (poste, entreprise, lieu). Par défaut seulement les offres non obsolètes. Renvoie au plus 30 offres.",
    input_schema: { type: "object", properties: { recherche: { type: "string" }, inclure_obsoletes: { type: "boolean" } }, required: ["recherche"], additionalProperties: false } },
  { name: "notes_examens", description: "Notes des examens officiels (Vie scolaire › Notes examens) : par diplôme (BTS CG, DCG, DSCG), année scolaire (ex. 2025-2026, défaut = la plus récente), UE facultative et seuil de note. Renvoie les étudiants concernés avec leurs notes et leur moyenne de l'année.",
    input_schema: { type: "object", properties: { diplome: { type: "string", enum: ["BTS CG", "DCG", "DSCG"] }, annee: { type: "string", description: "AAAA-AAAA, vide = la plus récente" },
      ue: { type: "string", description: "Numéro d'UE ou matière (ex. « 1 », « UE 3 », « anglais »), vide = toutes" }, note_min: { type: "number", description: "Note minimale incluse (ex. 10)" }, note_max: { type: "number", description: "Note maximale exclue" } },
      required: ["diplome"], additionalProperties: false } },
  { name: "statistiques", description: "Chiffres globaux : inscrits, préinscrits, prospects, sortis, avec ou sans alternance, partenaires, offres actives.",
    input_schema: { type: "object", properties: {}, additionalProperties: false } },
  { name: "alertes_a_venir", description: "Alertes et relances programmées (étudiants et entreprises) encore à faire.",
    input_schema: { type: "object", properties: {}, additionalProperties: false } },
  { name: "ajouter_note_etudiant", description: "ÉCRITURE — ajoute une note au carnet de route d'un étudiant. Seulement sur demande explicite.",
    input_schema: { type: "object", properties: { id: { type: "string" }, texte: { type: "string" }, visible_etudiant: { type: "boolean", description: "La note est-elle visible par l'étudiant (défaut false)" } }, required: ["id", "texte"], additionalProperties: false } },
  { name: "programmer_alerte_etudiant", description: "ÉCRITURE — programme une alerte/relance sur un étudiant. Seulement sur demande explicite.",
    input_schema: { type: "object", properties: { id: { type: "string" }, date: { type: "string", description: "Date AAAA-MM-JJ" }, message: { type: "string" } }, required: ["id", "date", "message"], additionalProperties: false } },
  { name: "ajouter_echange_entreprise", description: "ÉCRITURE — ajoute un échange (note de suivi) sur une entreprise. Seulement sur demande explicite.",
    input_schema: { type: "object", properties: { id: { type: "string" }, texte: { type: "string" } }, required: ["id", "texte"], additionalProperties: false } }
];

var __ASSIST_FICHIERS__ = [];
function _assistCampus_(c) { c = String(c || "").toUpperCase(); return c === "HECG_AIX" ? "Aix-en-Provence" : (c === "HECG" ? "Marseille" : c); }
function _assistCsv_(v) { v = String(v === null || v === undefined ? "" : v); return /[";\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }
function _assistNorm_(s) { return String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().trim(); }
function _assistMois_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM"); }
function _assistQuotas_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty("ASSIST_QUOTAS") || "{}"); } catch (e) { return {}; } }
function _assistQuotaDe_(ref) { var q = _assistQuotas_()[ref]; return q === undefined || q === null || q === "" ? ASSIST_QUOTA_DEFAUT : Number(q); }
function _assistConso_(ss, ref) {
  var ws = ss.getSheetByName(ASSIST_FEUILLE), mois = _assistMois_();
  if (!ws || ws.getLastRow() < 2) return { ligne: 0, entree: 0, sortie: 0, questions: 0 };
  var d = ws.getRange(2, 1, ws.getLastRow() - 1, 6).getValues();
  for (var i = 0; i < d.length; i++) if (String(d[i][0]) === mois && String(d[i][1]) === String(ref))
    return { ligne: i + 2, entree: Number(d[i][3]) || 0, sortie: Number(d[i][4]) || 0, questions: Number(d[i][5]) || 0 };
  return { ligne: 0, entree: 0, sortie: 0, questions: 0 };
}
function _assistAjouterConso_(ss, ref, nom, entree, sortie) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var ws = _pilFeuille_(ss, ASSIST_FEUILLE, ASSIST_H), c = _assistConso_(ss, ref), now = new Date();
    if (c.ligne) ws.getRange(c.ligne, 4, 1, 4).setValues([[c.entree + entree, c.sortie + sortie, c.questions + 1, now]]);
    else ws.appendRow([_assistMois_(), ref, nom, entree, sortie, 1, now]);
  } catch (e) { console.warn("conso assistant : " + e); }
  finally { try { lock.releaseLock(); } catch (eL) {} }
}

// Appel interne d'une action du CRM avec la session de l'utilisateur (mêmes contrôles que l'interface)
function _assistAction_(token, action, extra) {
  var corps = Object.assign({ action: action, sessionToken: token, _page: "assistant" }, extra || {});
  var out = doPostInner_({ postData: { contents: JSON.stringify(corps) } });
  try { return _sansMotDePasse_(JSON.parse(out.getContent())); } catch (e) { return { success: false, message: "Réponse illisible" }; }
}
function _assistTronquer_(obj, max) {
  var s = typeof obj === "string" ? obj : JSON.stringify(obj);
  max = max || 24000;
  return s.length > max ? s.slice(0, max) + "\n[… résultat tronqué : " + s.length + " caractères au total. Affine la recherche si besoin.]" : s;
}

function _assistOutil_(ss, sess, token, nom, inp) {
  var q = _assistNorm_(inp.recherche), mots = q.split(/\s+/).filter(Boolean);
  var contient = function (txt) { var t = _assistNorm_(txt); return mots.every(function (m) { return t.indexOf(m) !== -1; }); };
  var refus = function (action) { return _droitsControle_(ss, sess, action, { _page: "assistant" }); };
  var r;
  switch (nom) {
    case "chercher_etudiants": {
      if ((r = refus("getDashboardData"))) return { erreur: "Accès refusé : " + r };
      var d = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues(), res = [];
      for (var i = 1; i < d.length && res.length < 40; i++) {
        if (!d[i][0]) continue;
        var alt = String(d[i][13] || "").toLowerCase().indexOf("alternance") !== -1;
        if (inp.sans_alternance && alt) continue;
        var blob = [d[i][0], d[i][2], d[i][3], d[i][4], d[i][13], d[i][14], d[i][20], d[i][21], d[i][22], d[i][26]].join(" ");
        if (mots.length && !contient(blob)) continue;
        res.push({ id: d[i][0], nom: d[i][2], prenom: d[i][3], mail: d[i][4], classe: d[i][14], campus: d[i][22], statut: d[i][13], typologie: d[i][20], entreprise: d[i][21] });
      }
      return { nombre: res.length, etudiants: res };
    }
    case "exporter_etudiants": {
      if ((r = refus("getDashboardData"))) return { erreur: "Accès refusé : " + r };
      var typos = (inp.typologies && inp.typologies.length ? inp.typologies : ["INSCRIT"]).map(_assistNorm_);
      var camps = (inp.campus || []).map(_assistNorm_);
      var de = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues(), lignes = [];
      for (var x = 1; x < de.length; x++) {
        var e = de[x]; if (!e[0]) continue;
        if (typos.indexOf(_assistNorm_(e[20])) === -1) continue;
        var cp = _assistCampus_(e[22]);
        if (camps.length && camps.indexOf(_assistNorm_(cp)) === -1) continue;
        if (inp.sans_alternance && String(e[13] || "").toLowerCase().indexOf("alternance") !== -1) continue;
        if (mots.length && !contient([e[0], e[2], e[3], e[4], e[13], e[14], e[20], e[21], cp, e[26]].join(" "))) continue;
        lignes.push([cp, e[14], String(e[2] || "").toUpperCase(), e[3], e[4], e[26], e[5], e[13], e[21], e[20], e[0]]);
      }
      lignes.sort(function (a, b) { return (a[0] + a[1] + a[2] + a[3]).localeCompare(b[0] + b[1] + b[2] + b[3], "fr"); });
      var csv = [["Campus", "Classe", "Nom", "Prénom", "Mail perso", "Mail HECG", "Téléphone", "Statut", "Entreprise", "Typologie", "Id CRM"]].concat(lignes)
        .map(function (l) { return l.map(_assistCsv_).join(";"); }).join("\r\n");
      var base = String(inp.titre || "export etudiants").replace(/[^\w\- À-ÿ]+/g, "").trim().replace(/\s+/g, "_") || "export";
      var nomF = base + "_" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd") + ".csv";
      __ASSIST_FICHIERS__.push({ nom: nomF, csv: csv, lignes: lignes.length });
      if (!inp._sansLog) logAction_(sess.nom, sess.role, "Export", "Assistant IA — Export", "", nomF + " : " + lignes.length + " étudiant(s) (" + typos.join(", ") + (camps.length ? " ; " + camps.join(", ") : "") + (inp.recherche ? " ; « " + inp.recherche + " »" : "") + ")");
      var repartition = {}; lignes.forEach(function (l) { var k = l[0] + " — " + l[1]; repartition[k] = (repartition[k] || 0) + 1; });
      return { fichier: nomF, nombre: lignes.length, repartition: repartition, note: "Le fichier est proposé au téléchargement sous ta réponse : ne recopie pas la liste, donne le total et la répartition." };
    }
    case "dossier_etudiant":
      return _assistAction_(token, "getStudentDetails", { targetId: inp.id });
    case "chercher_entreprises": {
      if ((r = refus("getPartners"))) return { erreur: "Accès refusé : " + r };
      var p = getSheetSafe_(ss, "Partenariat").getDataRange().getValues(), ents = {}, ordre = [];
      for (var j = 1; j < p.length; j++) {
        var id = String(p[j][1] || "").trim(); if (!id) continue;
        if (!ents[id]) { ents[id] = { id: id, nom: String(p[j][2] || ""), contacts: [], blob: "" }; ordre.push(id); }
        ents[id].contacts.push([p[j][4], p[j][3], p[j][13], p[j][6], p[j][5]].filter(String).join(" · "));
        ents[id].blob += " " + p[j].join(" ");
      }
      var out = ordre.filter(function (k) { return !mots.length || contient(ents[k].nom + " " + ents[k].blob); }).slice(0, 30)
        .map(function (k) { return { id: k, nom: ents[k].nom, contacts: ents[k].contacts.slice(0, 5) }; });
      return { nombre: out.length, entreprises: out };
    }
    case "dossier_entreprise":
      return _assistAction_(token, "getPartnerDetails", { targetId: inp.id });
    case "chercher_offres": {
      if ((r = refus("getOffres"))) return { erreur: "Accès refusé : " + r };
      var o = getSheetSafe_(ss, "OFFRES").getDataRange().getValues(), offres = [];
      for (var k = o.length - 1; k >= 1 && offres.length < 30; k--) {
        if (!o[k][0]) continue;
        var qual = String(o[k][9] || "");
        if (!inp.inclure_obsoletes && /obsol/i.test(qual)) continue;
        if (mots.length && !contient([o[k][4], o[k][5], o[k][14], o[k][15], o[k][3]].join(" "))) continue;
        offres.push({ id: o[k][0], poste: o[k][14], entreprise: o[k][4], lieu: o[k][5], date: o[k][2] instanceof Date ? Utilities.formatDate(o[k][2], Session.getScriptTimeZone(), "dd/MM/yyyy") : String(o[k][2]), source: o[k][3], qualite: qual, partage: o[k][13], url: o[k][1] });
      }
      return { nombre: offres.length, offres: offres };
    }
    case "notes_examens": return _assistNotesData_(token, inp);
    case "statistiques": {
      var st = _assistAction_(token, "getStats", {});
      if (!st || st.success === false) return st;
      var compte = {}; Object.keys(st).forEach(function (c) { if (Array.isArray(st[c])) compte[c] = st[c].length; });
      ["inscrits", "preinscrits"].forEach(function (c) { if (Array.isArray(st[c])) compte[c + "_avec_alternance"] = st[c].filter(function (e) { return e.aAlternance; }).length; });
      return compte;
    }
    case "alertes_a_venir":
      return _assistAction_(token, "getAllAlerts", {});
    case "ajouter_note_etudiant":
      return _assistAction_(token, "addNote", { targetId: inp.id, contenu: inp.texte, visibleEtudiant: inp.visible_etudiant === true, idAuteur: sess.nom + " (assistant IA)", roleAuteur: sess.role });
    case "programmer_alerte_etudiant":
      return _assistAction_(token, "setStudentAlert", { targetId: inp.id, date: inp.date, message: inp.message, frequence: "Unique", destinataire: sess.email, idAuteur: sess.nom + " (assistant IA)", roleAuteur: sess.role });
    case "ajouter_echange_entreprise":
      return _assistAction_(token, "addPartnerNote", { id_entreprise: inp.id, texte: inp.texte, idAuteur: sess.nom + " (assistant IA)", roleAuteur: sess.role });
  }
  return { erreur: "Outil inconnu : " + nom };
}

function _assistAppelApi_(cle, messages) {
  var rep = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: { "x-api-key": cle, "anthropic-version": "2026-10-21" },
    payload: JSON.stringify({ model: ASSIST_MODELE, max_tokens: 16000, system: ASSIST_SYSTEME, tools: ASSIST_OUTILS,
      output_config: { effort: "medium" }, messages: messages })
  });
  _assistNoterLimites_("anthropic", rep);
  var code = rep.getResponseCode(), corps = {};
  try { corps = JSON.parse(rep.getContentText()); } catch (e) {}
  if (code !== 200) {
    var m = (corps.error && corps.error.message) || ("HTTP " + code);
    if (code === 401) m = "clé API invalide (à corriger dans Paramètres)";
    else if (code === 429) m = "trop de demandes simultanées, réessayez dans une minute";
    else if (/credit balance/i.test(m)) m = "crédit API épuisé sur le compte Anthropic";
    _assistCompter_("anthropic", 0, true);
    throw new Error(m);
  }
  var u = corps.usage || {};
  _assistCompter_("anthropic", (u.input_tokens || 0) + (u.cache_read_input_tokens || 0) + (u.cache_creation_input_tokens || 0) + (u.output_tokens || 0), false);
  return corps;
}

/** Point d'entrée : { op: "etat" | "question" | "config", ... } */
function handleAssistant_(p, ss) {
  var sess = _validateSession_(ss, p.sessionToken);
  if (!sess || sess.role === "Etudiant") return createJsonResponse_({ success: false, message: "Réservé à l'équipe." });
  var op = String(p.op || "etat"), props = PropertiesService.getScriptProperties();
  var maitre = PARAM_MASTER_EMAILS.indexOf(String(sess.email || "").toLowerCase()) !== -1;

  if (op === "etat") {
    var c = _assistConso_(ss, sess.ref), quota = _assistQuotaDe_(sess.ref);
    return createJsonResponse_(maitre ? { success: true, actif: !!_assistCleActive_(props), utilises: c.entree + c.sortie, quota: quota, questions: c.questions, modele: _assistModele_(props), equipe: _assistEquipe_(props) }
                                     : { success: true, actif: !!_assistCleActive_(props) });   // la consommation de jetons n'est visible que du compte maître
  }

  if (op === "config") {   // compte maître : clé, quotas, consommation de l'équipe
    if (!maitre) return createJsonResponse_({ success: false, message: "Réservé au compte maître." });
    var cleAct = props.getProperty("ANTHROPIC_API_KEY") || "";
    // Une clé Google collée dans le champ Anthropic : on la range dans le champ Gemini
    if (p.cle !== undefined && String(p.cle).trim() && !/^sk-ant-/.test(String(p.cle).trim()) && p.cleGemini === undefined) { p.cleGemini = p.cle; p.cle = undefined; }
    if (p.cle !== undefined && String(p.cle).trim()) {
      var nv = String(p.cle).trim();
      if (!/^sk-ant-/.test(nv)) return createJsonResponse_({ success: false, message: "Une clé API Anthropic commence par « sk-ant- »." });
      props.setProperty("ANTHROPIC_API_KEY", nv); cleAct = nv;
      logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Configuration", "", "Clé API Anthropic enregistrée (…" + nv.slice(-4) + ")");
    }
    if (p.cleGemini !== undefined && String(p.cleGemini).trim()) {
      var ng = String(p.cleGemini).replace(/\s+/g, "");
      if (ng.length < 20 || ng.length > 300) return createJsonResponse_({ success: false, message: "Clé Gemini incomplète : recopiez-la entière depuis aistudio.google.com › Get API key." });
      // Vérification réelle auprès de Google (liste des modèles : gratuit, ne consomme pas de quota de génération)
      var test = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models?pageSize=1", { method: "get", muteHttpExceptions: true, headers: { "x-goog-api-key": ng } });
      if (test.getResponseCode() !== 200) {
        var mt = ""; try { mt = (JSON.parse(test.getContentText()).error || {}).message || ""; } catch (eT) {}
        logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Configuration", "", "Clé API Gemini refusée par Google (HTTP " + test.getResponseCode() + ")");
        return createJsonResponse_({ success: false, message: "Google refuse cette clé (HTTP " + test.getResponseCode() + ")" + (mt ? " : " + mt : "") + ". Vérifiez-la dans aistudio.google.com › Get API key." });
      }
      props.setProperty("GEMINI_API_KEY", ng);
      logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Configuration", "", "Clé API Gemini enregistrée (…" + ng.slice(-4) + ")");
    }
    if (p.testerGemini) {   // diagnostic : petite génération sans outils, réponse brute de Google
      var kT = props.getProperty("GEMINI_API_KEY") || "", modT = props.getProperty("GEMINI_MODELE") || ASSIST_GEMINI_DEFAUT;
      if (!kT) return createJsonResponse_({ success: false, message: "Aucune clé Gemini enregistrée." });
      var essais = [modT, "gemini-flash-lite-latest", "gemini-flash-latest"].filter(function (x, i, a) { return a.indexOf(x) === i; }), lignes = [];
      essais.forEach(function (mo) {
        var r = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + encodeURIComponent(mo) + ":generateContent", { method: "post", contentType: "application/json", muteHttpExceptions: true,
          headers: { "x-goog-api-key": kT }, payload: JSON.stringify({ contents: [{ role: "user", parts: [{ text: "Réponds seulement : OK" }] }], generationConfig: { maxOutputTokens: 50 } }) });
        var cT = r.getResponseCode(), bT = {}; try { bT = JSON.parse(r.getContentText()); } catch (eT) {}
        lignes.push({ modele: mo, http: cT, ok: cT === 200, message: cT === 200 ? "OK" : ((bT.error && ((bT.error.status || "") + " — " + bT.error.message)) || r.getContentText().slice(0, 300)) });
      });
      logAction_(sess.nom, sess.role, "Consultation", "Assistant IA — Configuration", "", "Test Gemini : " + lignes.map(function (l) { return l.modele + "=" + l.http; }).join(", "));
      return createJsonResponse_({ success: true, test: lignes });
    }
    if (p.modeleGemini !== undefined) {
      var mg = String(p.modeleGemini).trim();
      if (mg && !/^[a-z0-9.\-]+$/i.test(mg)) return createJsonResponse_({ success: false, message: "Nom de modèle invalide." });
      if (mg) props.setProperty("GEMINI_MODELE", mg); else props.deleteProperty("GEMINI_MODELE");
      logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Configuration", "", "Modèle Gemini : " + (mg || ASSIST_GEMINI_DEFAUT + " (défaut)"));
    }
    var rMis = _assistConfigMistral_(p, props, sess);
    if (rMis) return rMis;
    if (p.supprimerCleGemini) { props.deleteProperty("GEMINI_API_KEY"); logAction_(sess.nom, sess.role, "Suppression", "Assistant IA — Configuration", "", "Clé API Gemini supprimée"); }
    if (p.fournisseur === "gemini" || p.fournisseur === "anthropic" || p.fournisseur === "mistral") {
      if (p.fournisseur !== _assistFournisseur_(props)) {
        props.setProperty("ASSIST_FOURNISSEUR", p.fournisseur);
        logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Configuration", "", "Moteur de l'assistant : " + ASSIST_NOMS_MOTEURS[p.fournisseur]);
      }
    }
    if (p.limiteJour !== undefined) {
      var lj = String(p.limiteJour).trim();
      if (lj === "") props.deleteProperty("ASSIST_LIMITE_JOUR");
      else if (!isNaN(Number(lj)) && Number(lj) > 0) props.setProperty("ASSIST_LIMITE_JOUR", String(Math.round(Number(lj))));
      logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Compteur", "", "Limite quotidienne de requêtes : " + (lj || "aucune"));
    }
    if (p.supprimerCle) { props.deleteProperty("ANTHROPIC_API_KEY"); cleAct = ""; logAction_(sess.nom, sess.role, "Suppression", "Assistant IA — Configuration", "", "Clé API Anthropic supprimée (assistant désactivé)"); }
    if (p.quotas && typeof p.quotas === "object") {
      var qs = _assistQuotas_(), chg = [];
      Object.keys(p.quotas).forEach(function (ref) {
        var v = p.quotas[ref];
        if (v === "" || v === null) { if (qs[ref] !== undefined) { delete qs[ref]; chg.push(ref + " → défaut"); } }
        else if (!isNaN(Number(v)) && Number(v) >= 0 && Number(qs[ref]) !== Number(v)) { qs[ref] = Number(v); chg.push(ref + " → " + Number(v)); }
      });
      props.setProperty("ASSIST_QUOTAS", JSON.stringify(qs));
      if (chg.length) logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Quotas", "", "Quotas de jetons modifiés : " + chg.join(", "));
    }
    var ws = ss.getSheetByName(ASSIST_FEUILLE), mois = _assistMois_(), conso = [];
    if (ws && ws.getLastRow() > 1) ws.getRange(2, 1, ws.getLastRow() - 1, 7).getValues().forEach(function (r) { if (String(r[0]) === mois) conso.push({ ref: String(r[1]), nom: r[2], jetons: (Number(r[3]) || 0) + (Number(r[4]) || 0), questions: Number(r[5]) || 0 }); });
    return createJsonResponse_({ success: true, cle: cleAct ? "sk-ant-…" + cleAct.slice(-4) : "", quotaDefaut: ASSIST_QUOTA_DEFAUT, quotas: _assistQuotas_(), conso: conso, mois: mois, modele: _assistModele_(props),
      compteur: _assistCompteurLire_(props), limitesPlateforme: _assistLimitesLire_(props), limiteJour: Number(props.getProperty("ASSIST_LIMITE_JOUR")) || 0,
      cleMistral: props.getProperty("MISTRAL_API_KEY") ? "…" + props.getProperty("MISTRAL_API_KEY").slice(-4) : "",
      fournisseur: _assistFournisseur_(props), cleGemini: props.getProperty("GEMINI_API_KEY") ? "…" + props.getProperty("GEMINI_API_KEY").slice(-4) : "" });
  }

  if (op === "question") {
    __ASSIST_T0__ = Date.now();
    var four = _assistFournisseur_(props), cle = _assistCleActive_(props);
    // 1. Mode gratuit : demandes courantes traitées dans le CRM, sans IA
    var tq = String(p.texte || "").trim().slice(0, 4000);
    __ASSIST_FICHIERS__ = [];
    // « exporte-les » après un comptage : on reprend la question précédente
    if (/^(exporte.?les|export(e)?( moi)?( la liste| le fichier)?|le fichier)\s*[.!]?$/i.test(_assistNorm_(tq)) && p.derniereQuestion) tq = "export " + String(p.derniereQuestion).slice(0, 500);
    var loc = null;
    try { loc = tq ? _assistLocal_(ss, sess, p.sessionToken, tq) : null; } catch (eL) { loc = { texte: "Erreur : " + (eL.message || eL), intention: "erreur" }; }
    if (loc) {
      logAction_(sess.nom, sess.role, "Action", "Assistant IA — Mode gratuit", "", loc.intention + " : " + tq.slice(0, 250));
      var cL = _assistConso_(ss, sess.ref);
      return createJsonResponse_({ success: true, gratuit: true, texte: loc.texte, liens: loc.liens || [], aller: !!loc.aller, messages: Array.isArray(p.messages) ? p.messages : [], jetons: 0,
        utilises: cL.entree + cL.sortie, quota: _assistQuotaDe_(sess.ref), fichiers: __ASSIST_FICHIERS__, actif: !!cle });
    }
    if (!cle) return createJsonResponse_({ success: true, gratuit: true, incompris: true, messages: Array.isArray(p.messages) ? p.messages : [], fichiers: [], actif: false,
      texte: "Je n'ai pas compris cette demande en mode gratuit (l'IA complète n'est pas activée).\n\n" + ASSIST_AIDE_GRATUIT });
    var co = _assistConso_(ss, sess.ref), q = _assistQuotaDe_(sess.ref);
    if (co.entree + co.sortie >= q) return createJsonResponse_({ success: false, quota: true, message: "Votre quota mensuel de l'assistant est atteint. Il se renouvelle le 1er du mois ; m.mokhtari@hecg.fr peut l'augmenter." });
    var texte = String(p.texte || "").trim().slice(0, 4000);
    if (!texte) return createJsonResponse_({ success: false, message: "Question vide." });
    if (four === "gemini" || four === "mistral") {
      var nomM = four === "gemini" ? "Gemini" : "Mistral";
      try { return four === "gemini" ? _assistQuestionGemini_(ss, sess, p, props, cle, texte, q) : _assistQuestionMistral_(ss, sess, p, props, cle, texte, q); }
      catch (eG) {
        var detail = String((eG && eG.message) || eG) + (eG && eG.stack ? " | " + String(eG.stack).split("\n").slice(0, 3).join(" / ") : "");
        try { logAction_(sess.nom, sess.role, "Action", "Assistant IA — Erreur", "", "[" + nomM + "] plantage : " + detail.slice(0, 400)); } catch (eL2) {}
        return createJsonResponse_({ success: false, message: "Assistant indisponible (" + nomM + ") : " + String((eG && eG.message) || eG) });
      }
    }
    // Historique renvoyé tel quel par le client (blocs de réflexion et d'outils inclus, sans modification)
    var messages = _assistHistoConvertir_(Array.isArray(p.messages) ? p.messages.slice() : [], "anthropic");
    if (messages.length > 60) return createJsonResponse_({ success: false, message: "Conversation trop longue : démarrez une nouvelle conversation." });
    messages.push({ role: "user", content: [{ type: "text", text: texte }] });
    logAction_(sess.nom, sess.role, "Action", "Assistant IA — Question", "", texte.slice(0, 300));
    var entree = 0, sortie = 0, outilsUtilises = [], reponse = null;
    __ASSIST_FICHIERS__ = [];
    try {
      for (var tour = 0; tour <= ASSIST_MAX_TOURS; tour++) {
        reponse = _assistAppelApi_(cle, messages);
        entree += (reponse.usage && (reponse.usage.input_tokens + (reponse.usage.cache_read_input_tokens || 0) + (reponse.usage.cache_creation_input_tokens || 0))) || 0;
        sortie += (reponse.usage && reponse.usage.output_tokens) || 0;
        messages.push({ role: "assistant", content: reponse.content });
        if (reponse.stop_reason === "refusal") break;
        if (reponse.stop_reason !== "tool_use") break;
        if (tour === ASSIST_MAX_TOURS) break;
        var resultats = [];
        reponse.content.forEach(function (b) {
          if (b.type !== "tool_use") return;
          var res, err = false;
          try { res = _assistOutil_(ss, sess, p.sessionToken, b.name, b.input || {}); }
          catch (eO) { res = { erreur: String(eO.message || eO) }; err = true; }
          if (res && (res.erreur || res.success === false)) err = true;
          outilsUtilises.push(b.name);
          var ecriture = /^(ajouter|programmer)/.test(b.name);
          logAction_(sess.nom, sess.role, ecriture ? "Création" : "Consultation", "Assistant IA — " + (ecriture ? "Écriture" : "Outil"), String((b.input || {}).id || ""),
            b.name + " " + JSON.stringify(b.input || {}).slice(0, 250) + (err ? " → refus/erreur : " + String((res && (res.erreur || res.message)) || "").slice(0, 120) : ""));
          resultats.push({ type: "tool_result", tool_use_id: b.id, content: _assistTronquer_(res), is_error: err });
        });
        messages.push({ role: "user", content: resultats });
      }
    } catch (e) {
      _assistAjouterConso_(ss, sess.ref, sess.nom, entree, sortie);
      logAction_(sess.nom, sess.role, "Action", "Assistant IA — Erreur", "", String(e.message || e).slice(0, 200));
      return createJsonResponse_({ success: false, message: "Assistant indisponible : " + (e.message || e) });
    }
    _assistAjouterConso_(ss, sess.ref, sess.nom, entree, sortie);
    var txt = (reponse && reponse.content || []).filter(function (b) { return b.type === "text"; }).map(function (b) { return b.text; }).join("\n").trim();
    if (reponse && reponse.stop_reason === "refusal") txt = "Je ne peux pas répondre à cette demande.";
    else if (reponse && reponse.stop_reason === "tool_use") txt = (txt ? txt + "\n\n" : "") + "(J'ai atteint la limite d'étapes pour cette question : reformulez ou précisez la demande.)";
    else if (!txt) txt = "(pas de réponse)";
    logAction_(sess.nom, sess.role, "Action", "Assistant IA — Réponse", "", (entree + sortie) + " jetons" + (outilsUtilises.length ? " · outils : " + outilsUtilises.join(", ") : "") + " · " + txt.slice(0, 200));
    var c2 = _assistConso_(ss, sess.ref);
    return createJsonResponse_({ success: true, texte: txt, messages: messages, jetons: entree + sortie, utilises: c2.entree + c2.sortie, quota: q, fichiers: __ASSIST_FICHIERS__, equipe: maitre ? _assistEquipe_(props) : null });
  }
  return createJsonResponse_({ success: false, message: "Opération inconnue." });
}

/* ═══════════ MODE GRATUIT (sans IA) — 18/12/2026 ═══════════
   Les demandes courantes sont comprises par des règles simples, exécutées dans le CRM :
   aucun appel à un service d'IA, aucun coût, aucune donnée qui sort. Tenté AVANT l'IA.
   · export / liste / fichier d'étudiants (classe, campus, typologie, sans alternance)
   · « combien d'étudiants… » (mêmes critères, sans fichier)
   · « qui a été le plus actif cette semaine / aujourd'hui / ce mois » (administrateurs)
   · « aide » : ce que le mode gratuit sait faire. */
var ASSIST_AIDE_GRATUIT = "Voici ce que je sais faire **gratuitement**, sans IA :\n" +
  "- **Notes d'examens** : « qui a eu plus de 10/20 au DSCG cette année ? », « notes de l'UE 1 du DCG 2025-2026 », « moyennes du BTS »\n" +
  "- **Renseignements** : « qui sont les formateurs en mathématiques ? », « formateurs de DSCG1A », « infos sur Cabinet Clere », « coordonnées de Dupont », « offres de comptable à Aix », « chiffres clés »\n" +
  "- **Utilisation de l'application** : « comment partager une offre ? », « où trouver l'historique ? » (réponse tirée des guides)\n" +
  "- **Vous emmener** sur une fiche ou une page : « amène-moi sur le dossier du partenaire Cabinet Clere », « ouvre le dossier de Dupont », « va sur les offres »\n" +
  "- **Exports d'étudiants** : « exporte les DSCG d'Aix et de Marseille », « liste des BTS sans alternance », « export des prospects Bachelor »\n" +
  "- **Comptages** : « combien d'inscrits sans alternance ? », « combien de DSCG à Aix ? »\n" +
  "- **Activité de l'équipe** (administrateurs) : « qui a été le plus actif cette semaine ? », « activité d'aujourd'hui », « classement du mois dernier »";

// ── Navigation : « amène-moi sur le dossier du partenaire X », « ouvre la fiche de l'étudiant Y », « va sur les offres »
var ASSIST_PAGES = [
  { re: /\b(offres?|annonces?|bourse)\b/, url: "offres.html", nom: "Offres" },
  { re: /\b(alertes?|relances?)\b/, url: "alertes.html", nom: "Alertes" },
  { re: /\b(statistiques?|stats?|chiffres|pilotage 360)\b/, url: "statistiques.html", nom: "Statistiques" },
  { re: /\b(historique|journal)\b/, url: "historique.html", nom: "Historique" },
  { re: /\b(parametres?|reglages?)\b/, url: "parametres.html", nom: "Paramètres" },
  { re: /\b(campagnes?|communication|mailing)\b/, url: "campagnes.html", nom: "Communication" },
  { re: /\b(taches?|missions?)\b/, url: "missions.html", nom: "Tâches" },
  { re: /\b(vie scolaire)\b/, url: "vie_scolaire.html", nom: "Vie scolaire" },
  { re: /\b(pilotage|workspace)\b/, url: "pilotage.html", nom: "Pilotage Workspace" },
  { re: /\b(trophees?|badges?)\b/, url: "trophees.html", nom: "Trophées" },
  { re: /\b(guides?|aide en ligne|mode d emploi)\b/, url: "guide.html", nom: "Guides" },
  { re: /\b(prospects? entreprises?|vivier)\b/, url: "prospects.html", nom: "Vivier prospects" },
  { re: /\b(cv|curriculum)\b/, url: "cv.html", nom: "CV" },
  { re: /\b(partenaires|entreprises|accueil des partenaires)\b/, url: "partenaires.html", nom: "Entreprises" },
  { re: /\b(etudiants|eleves|accueil|tableau de bord)\b/, url: "dashboard.html", nom: "Étudiants" }
];
var ASSIST_MOTS_VIDES = /^(amene|emmene|ramene|conduis|redirige|dirige|ouvre|ouvrir|affiche|montre|acceder|accede|aller|va|vas|allons|emmener|amener|rediriger|lien|moi|nous|me|m|sur|vers|au|aux|a|dans|le|la|les|l|du|de|des|d|un|une|dossier|fiche|page|profil|partenaire|entreprise|societe|etudiant|etudiante|eleve|stp|svp|merci|s|il|te|plait|vous|peux|tu|pourrais|est|ce|que|qui|son|sa|ses|mon|ma|mes|the|en|pour|direct|directement)$/;
var ASSIST_MOTS_SOCIETE = /^(cabinet|societe|sas|sarl|sa|eurl|sasu|groupe|expertise|expert|experts|comptable|comptables|conseil|cie|et|associes)$/;

function _assistNaviguer_(ss, qn) {
  var veutEnt = /\b(partenaire|entreprise|societe|cabinet|employeur)\b/.test(qn);
  var veutEtu = /\b(etudiante?|eleve|alternant|apprenti)\b/.test(qn);
  var veutFiche = /\b(dossier|fiche|profil)\b/.test(qn) || veutEnt || veutEtu;
  var mots = qn.replace(/[^a-z0-9 ]+/g, " ").split(/\s+/).filter(function (w) { return w && !ASSIST_MOTS_VIDES.test(w); });
  // Page de l'application (sans nom propre derrière)
  if (!veutFiche || !mots.length) {
    for (var i = 0; i < ASSIST_PAGES.length; i++) if (ASSIST_PAGES[i].re.test(qn))
      return { texte: "Je vous emmène sur la page **" + ASSIST_PAGES[i].nom + "**.", liens: [{ url: ASSIST_PAGES[i].url, nom: ASSIST_PAGES[i].nom }], aller: true };
    if (!mots.length) return null;
  }
  var tous = mots, distinctifs = mots.filter(function (w) { return !ASSIST_MOTS_SOCIETE.test(w); });
  function correspond(nom, liste) { if (!liste.length) return false; var n = " " + _assistNorm_(nom).replace(/[^a-z0-9]+/g, " ") + " "; return liste.every(function (w) { return n.indexOf(" " + w) !== -1; }); }
  var res = [];
  if (!veutEtu) {
    var dp = getSheetSafe_(ss, "Partenariat").getDataRange().getValues(), vus = {};
    [tous, distinctifs].some(function (liste) {
      for (var r = 1; r < dp.length; r++) {
        var id = String(dp[r][1] || "").trim(), nom = String(dp[r][2] || "").trim();
        if (!id || vus[id] || !correspond(nom, liste)) continue;
        vus[id] = 1; res.push({ url: "dossier_partenaire.html?id=" + encodeURIComponent(id), nom: nom + (dp[r][12] ? " (" + String(dp[r][12]).trim() + ")" : ""), type: "Entreprise" });
      }
      return res.length > 0;
    });
  }
  if (!veutEnt) {
    var de = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    for (var k = 1; k < de.length; k++) {
      var idE = String(de[k][0] || "").trim(); if (!idE) continue;
      var nomE = String(de[k][3] || "").trim() + " " + String(de[k][2] || "").trim();
      if (correspond(nomE, distinctifs.length ? distinctifs : tous)) res.push({ url: "dossier.html?id=" + encodeURIComponent(idE), nom: nomE.trim() + (de[k][14] ? " — " + String(de[k][14]).trim() : ""), type: "Étudiant" });
    }
  }
  var cherche = (distinctifs.length ? distinctifs : tous).join(" ");
  if (!res.length) return { texte: "Je n'ai trouvé aucun" + (veutEtu ? " étudiant" : veutEnt ? "e entreprise" : " dossier") + " correspondant à « " + cherche + " ». Vérifiez l'orthographe ou tapez seulement une partie du nom." };
  if (res.length === 1) return { texte: "Je vous emmène sur le dossier **" + res[0].nom + "** (" + res[0].type.toLowerCase() + ").", liens: res, aller: true };
  var max = 8;
  return { texte: res.length + " dossiers correspondent à « " + cherche + " »" + (res.length > max ? " (les " + max + " premiers ci-dessous ; précisez le nom pour affiner)" : "") + ". Choisissez :", liens: res.slice(0, max) };
}

function _assistCriteresEtu_(ss, qn) {
  var de = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
  // Vocabulaire des classes (ex. AIX_DSCG1 → aix, dscg, dscg1) et des typologies présentes
  var vocab = {}, typos = {};
  for (var i = 1; i < de.length; i++) {
    String(de[i][14] || "").toLowerCase().split(/[^a-z0-9]+/).forEach(function (t) { if (t.length >= 2) { vocab[t] = 1; vocab[t.replace(/\d+$/, "")] = 1; } });
    if (de[i][20]) typos[String(de[i][20]).trim()] = 1;
  }
  ["aix", "hecg", "marseille", "de", "la", "le", "les", "et", "des", "en", "a"].forEach(function (m) { delete vocab[m]; });
  var cles = Object.keys(vocab);   // un mot compte s'il est un code de classe ou le début d'un code (« bts » → BTSCG1)
  var mots = qn.replace(/[^a-z0-9 ]+/g, " ").split(/\s+/).filter(function (m) { return m && (vocab[m] || (m.length >= 3 && cles.some(function (k) { return k.indexOf(m) === 0; }))); });
  var camps = [];
  if (/\baix\b/.test(qn)) camps.push("aix-en-provence");
  if (/marseille/.test(qn)) camps.push("marseille");
  var tl = Object.keys(typos), choix = [];
  if (/prospect|pre.?inscri/.test(qn)) choix = choix.concat(tl.filter(function (t) { return /PROSP|PRE/i.test(t); }));
  if (/sorti|ancien|alumni|diplome/.test(qn)) choix = choix.concat(tl.filter(function (t) { return /SORTI|ALUMNI/i.test(t); }));
  if (/\binscrit/.test(qn) || !choix.length) choix = choix.concat(tl.filter(function (t) { return /^INSCRIT$/i.test(t); }));
  if (/\btous\b|\btoutes\b|tout statut/.test(qn) && !/inscrit|prospect|sorti/.test(qn)) choix = tl;
  return { recherche: mots.join(" "), campus: camps.length === 2 ? [] : camps.map(function (c) { return c === "marseille" ? "Marseille" : "Aix-en-Provence"; }),
    typologies: choix.length ? choix.filter(function (t, k) { return choix.indexOf(t) === k; }) : ["INSCRIT"], sans_alternance: /sans (alternance|entreprise|contrat|employeur)/.test(qn) };
}

function _assistActivite_(ss, sess, qn) {
  var maitre = PARAM_MASTER_EMAILS.indexOf(String(sess.email || "").toLowerCase()) !== -1;
  if (sess.role !== "Administrateur" && !maitre) return { texte: "Le classement d'activité de l'équipe est réservé aux administrateurs." };
  var tz = Session.getScriptTimeZone(), now = new Date(), debut = new Date(now), fin = now, lib;
  debut.setHours(0, 0, 0, 0);
  if (/hier/.test(qn)) { debut.setDate(debut.getDate() - 1); fin = new Date(debut); fin.setHours(23, 59, 59); lib = "hier"; }
  else if (/aujourd|ce jour|du jour/.test(qn)) lib = "aujourd'hui";
  else if (/mois dernier/.test(qn)) { debut = new Date(now.getFullYear(), now.getMonth() - 1, 1); fin = new Date(now.getFullYear(), now.getMonth(), 0, 23, 59, 59); lib = "le mois dernier"; }
  else if (/mois/.test(qn)) { debut = new Date(now.getFullYear(), now.getMonth(), 1); lib = "ce mois-ci"; }
  else if (/semaine derniere|semaine passee/.test(qn)) { var j = (debut.getDay() + 6) % 7; debut.setDate(debut.getDate() - j - 7); fin = new Date(debut); fin.setDate(fin.getDate() + 6); fin.setHours(23, 59, 59); lib = "la semaine dernière"; }
  else { debut.setDate(debut.getDate() - (debut.getDay() + 6) % 7); lib = "cette semaine (depuis lundi)"; }
  var ws = getSheetSafe_(ss, "HISTORIQUE"), n = ws.getLastRow();
  if (n < 2) return { texte: "L'historique est vide." };
  // Lecture depuis la fin (ordre chronologique) jusqu'à sortir de la période
  var par = {}, cats = {}, total = 0, pas = 3000, bas = n;
  while (bas >= 2) {
    var haut = Math.max(2, bas - pas + 1), v = ws.getRange(haut, 2, bas - haut + 1, 5).getValues(), stop = false;
    for (var i = v.length - 1; i >= 0; i--) {
      var d = v[i][0] instanceof Date ? v[i][0] : null; if (!d) continue;
      if (d < debut) { stop = true; break; }
      if (d > fin) continue;
      var a = String(v[i][1] || "Inconnu").trim(), c = String(v[i][4] || "").split(" — ")[0];
      if (/^(systeme|système|automate|robot|trigger|inconnu)/i.test(a)) continue;
      par[a] = (par[a] || 0) + 1; total++;
      cats[a] = cats[a] || {}; cats[a][c] = (cats[a][c] || 0) + 1;
    }
    if (stop) break; bas = haut - 1;
  }
  var cl = Object.keys(par).sort(function (x, y) { return par[y] - par[x]; });
  if (!cl.length) return { texte: "Aucune action enregistrée " + lib + "." };
  var top = function (a) { return Object.keys(cats[a]).sort(function (x, y) { return cats[a][y] - cats[a][x]; }).slice(0, 3).map(function (c) { return c + " (" + cats[a][c] + ")"; }).join(", "); };
  var t = "Le plus actif " + lib + " : **" + cl[0] + "** avec **" + par[cl[0]] + " actions** — surtout " + top(cl[0]) + ".\n\nClassement (" + total + " actions au total) :\n" +
    cl.slice(0, 10).map(function (a, k) { return (k + 1) + ". " + a + " — " + par[a] + " action" + (par[a] > 1 ? "s" : ""); }).join("\n");
  return { texte: t };
}

function _assistLocal_(ss, sess, token, texte) {
  var qn = _assistNorm_(texte).replace(/[’']/g, " ");
  if (/^(aide|help|\?|que sais.tu faire|tu sais faire quoi)/.test(qn)) return { texte: ASSIST_AIDE_GRATUIT, intention: "aide" };
  // « comment… / où… / à quoi sert… » : question sur l'utilisation → recherche dans les guides (navigateur)
  if (/^(comment|ou (est|sont|se trouve|trouver|puis|peut)|a quoi (sert|servent)|pourquoi|est.ce que (je|on) (peux|peut)|puis.je|peut.on|c est quoi (le|la|l) (module|page|onglet|bouton))\b/.test(qn)) return null;
  if (/(plus actif|plus active|plus actifs|classement|qui a (le plus|fait le plus)|activite (de l equipe|d aujourd|de la semaine|du mois|cette|ce mois|hier))/.test(qn)) {
    var r = _assistActivite_(ss, sess, qn); r.intention = "activité"; return r;
  }
  if (/\b(amene|emmene|ramene|conduis|redirige|dirige|ouvre|ouvrir|affiche|montre|acceder|accede|aller|va|vas|allons|emmener|amener|rediriger|lien)\b/.test(qn) && !/(export|fichier|excel|csv|combien)/.test(qn)) {
    var nav = _assistNaviguer_(ss, qn);
    if (nav) { nav.intention = "navigation"; return nav; }
  }
  if (/(notes? (d |des |aux )?(examens?|officiel)|examens? officiels?|\bmoyennes?\b|\d+ ?\/ ?20|\b(admis|recus|reussi|reussite|recales?)\b|\bue ?\d)/.test(qn) && /\b(dscg|dcg|bts)\b/.test(qn) && !/\b(ajoute|ajouter|ecris|saisis|saisir)\b/.test(qn)) {
    var no = _assistNotes_(token, qn); no.intention = "notes examens"; return no;
  }
  if (/\b(formateurs?|formatrices?|profs?|professeurs?|enseignants?|enseignantes?|intervenants?|intervenantes?)\b/.test(qn) || /\bqui (enseigne|fait cours|donne (le|les) cours)\b/.test(qn)) {
    var fo = _assistFormateurs_(ss, sess, qn); fo.intention = "formateurs"; return fo;
  }
  if (/\b(offres?|annonces?)\b/.test(qn) && !/(export|fichier|excel|csv)/.test(qn)) {
    var of = _assistOffresInfo_(ss, sess, token, qn); of.intention = "offres"; return of;
  }
  if (/(chiffres? cles|statistiques|stats|tableau de bord|bilan|combien (d|de) (entreprises|partenaires|offres|prospects))/.test(qn)) {
    var ch = _assistChiffres_(ss, sess, token); ch.intention = "chiffres"; return ch;
  }
  var etuCtx = /(etudiant|eleve|inscrit|prospect|alumni|sorti|classe|dscg|bts|bachelor|mcg|dcg|alternan|campus|aix|marseille)/.test(qn);
  if (/(export|liste|fichier|excel|csv|tableau)/.test(qn) && etuCtx) {
    var c = _assistCriteresEtu_(ss, qn);
    c.titre = ("export " + (c.recherche || "etudiants") + (c.campus.length ? " " + c.campus.join(" ") : "")).trim();
    var res = _assistOutil_(ss, sess, token, "exporter_etudiants", c);
    if (res.erreur) return { texte: res.erreur, intention: "export" };
    var rep = Object.keys(res.repartition || {}).sort().map(function (k) { return "- " + k + " : " + res.repartition[k]; }).join("\n");
    return { texte: "Voici l'export : **" + res.nombre + " étudiant" + (res.nombre > 1 ? "s" : "") + "** (" + c.typologies.join(", ") + (c.sans_alternance ? ", sans alternance" : "") + ").\n" + rep + "\n\nLe fichier est à télécharger juste en dessous.", intention: "export" };
  }
  if (/^combien|nombre d/.test(qn) && etuCtx) {
    var c2 = _assistCriteresEtu_(ss, qn); c2.titre = "comptage"; c2._sansLog = true;
    var avant = __ASSIST_FICHIERS__.length, res2 = _assistOutil_(ss, sess, token, "exporter_etudiants", c2);
    __ASSIST_FICHIERS__.length = avant;   // pas de fichier pour un simple comptage
    if (res2.erreur) return { texte: res2.erreur, intention: "comptage" };
    var rep2 = Object.keys(res2.repartition || {}).sort().map(function (k) { return "- " + k + " : " + res2.repartition[k]; }).join("\n");
    return { texte: "**" + res2.nombre + " étudiant" + (res2.nombre > 1 ? "s" : "") + "** (" + c2.typologies.join(", ") + (c2.sans_alternance ? ", sans alternance" : "") + ").\n" + rep2 + "\n\nDites « exporte-les » si vous voulez le fichier.", intention: "comptage" };
  }
  // Dernier recours : fiche express d'une personne ou d'une entreprise citée par son nom
  var fi = _assistFiche_(ss, sess, qn);
  if (fi) { fi.intention = "fiche"; return fi; }
  return null;
}

/* ═══════════ MODE GRATUIT — RENSEIGNEMENTS (18/12/2026) ═══════════
   Formateurs par matière/classe, fiche d'une personne ou d'une entreprise, offres, chiffres clés.
   Chaque lecture passe par _droitsControle_ (mêmes droits que les pages). Les questions
   « comment… / où… / à quoi sert… » sont laissées au navigateur, qui cherche dans les guides. */
var ASSIST_VIDES_INFO = /^(qui|quels?|quelles?|est|sont|ce|c|les|le|la|l|des|de|du|d|un|une|en|au|aux|a|pour|sur|dans|et|ou|me|moi|nous|donne|donnez|dis|dites|montre|liste|lister|trouve|cherche|recherche|peux|tu|vous|il|y|t|qu|que|quoi|infos?|informations?|renseignements?|coordonnees|telephone|tel|mail|email|numero|contact|contacts|fiche|dossier|parle|sur|svp|stp|merci|moi|connais|avons|ont|a|as|est|il|elle|actuellement|actuels?|actuelles?|en ce moment|tous|toutes|tout)$/;
var ASSIST_SYN_MATIERE = { maths: "math", math: "math", mathematique: "math", mathematiques: "math", mathematics: "math", compta: "compta", comptabilite: "compta", comptable: "compta", economie: "econ", eco: "econ", economique: "econ", fiscalite: "fisc", fiscal: "fisc", fisc: "fisc", anglais: "angl", english: "angl", informatique: "info", info: "info", francais: "fran", management: "manag", marketing: "market", gestion: "gesti", finance: "financ", finances: "financ", droit: "droit", juridique: "droit", culture: "cultur", audit: "audit", social: "social", paie: "paie", espagnol: "espagn", allemand: "allem", memoire: "memoir", stats: "statist", statistiques: "statist" };

function _assistMotsUtiles_(qn, vides) {
  return qn.replace(/[^a-z0-9 ]+/g, " ").split(/\s+/).filter(function (w) { return w && w.length > 1 && !vides.test(w); });
}
function _assistRacine_(w) { return ASSIST_SYN_MATIERE[w] || w.slice(0, Math.min(w.length, 5)); }
function _assistTokens_(t) { return _assistNorm_(t).replace(/[^a-z0-9]+/g, " ").split(" ").filter(Boolean); }
function _assistDateFr_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), "dd/MM/yyyy") : String(v || ""); }

function _assistFormateurs_(ss, sess, qn) {
  var refus = _droitsControle_(ss, sess, "getPersonnel", { _page: "assistant" });
  if (refus) return { texte: "Accès refusé : " + refus + "." };
  var ws; try { ws = getSheetSafe_(ss, "Adultes"); } catch (e) { ws = getSheetSafe_(ss, "FORMATEURS"); }
  var d = ws.getDataRange().getValues(), auj = new Date();
  var mots = _assistMotsUtiles_(qn, ASSIST_VIDES_INFO).filter(function (w) { return !/^(formateurs?|formatrices?|profs?|professeurs?|enseignants?|enseignantes?|intervenants?|intervenantes?|matieres?|enseigne|enseignent|cours|donne|donnent|font|fait|qui)$/.test(w); });
  // Une classe citée (ex. « dscg1a », « bts ») filtre sur les classes ; le reste porte sur les matières / le nom
  var res = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0] || !(d[i][1] || d[i][2])) continue;
    var sortie = d[i][10]; if (sortie instanceof Date && sortie < auj) continue;
    if (sortie && !(sortie instanceof Date) && String(sortie).trim()) continue;
    var tokMat = _assistTokens_(d[i][8]), tokCl = _assistTokens_(d[i][14]), tokNom = _assistTokens_(d[i][1] + " " + d[i][2]);
    var ok = mots.every(function (w) {
      var r = _assistRacine_(w);
      var dans = function (toks) { return toks.some(function (t) { return t.indexOf(r) === 0 || t.indexOf(w) === 0; }); };
      return dans(tokMat) || dans(tokCl) || dans(tokNom) || _assistNorm_(d[i][14]).indexOf(w) !== -1;
    });
    if (!ok) continue;
    res.push({ nom: (String(d[i][2] || "").trim() + " " + String(d[i][1] || "").trim().toUpperCase()).trim(), matieres: String(d[i][8] || "").trim(), classes: String(d[i][14] || "").trim(), mail: String(d[i][4] || d[i][3] || "").trim(), tel: String(d[i][11] || "").trim() });
  }
  var cible = mots.length ? "« " + mots.join(" ") + " »" : "";
  if (!res.length) return { texte: "Je n'ai trouvé aucun formateur en poste pour " + (cible || "cette demande") + ". Essayez avec un autre mot (ex. « maths », « comptabilité », « anglais », ou un nom de classe comme « DSCG1A »)." };
  res.sort(function (a, b) { return a.nom.localeCompare(b.nom, "fr"); });
  var max = 25, lignes = res.slice(0, max).map(function (f) {
    return "- **" + f.nom + "**" + (f.matieres ? " — " + f.matieres : " — (matières non renseignées)") + (f.classes ? "\n  Classes : " + f.classes.replace(/,/g, ", ") : "") + ((f.mail || f.tel) ? "\n  " + [f.mail, f.tel].filter(String).join(" · ") : "");
  });
  return { texte: "**" + res.length + " formateur" + (res.length > 1 ? "s" : "") + "** en poste" + (cible ? " pour " + cible : "") + " :\n" + lignes.join("\n") + (res.length > max ? "\n… et " + (res.length - max) + " autres : précisez la demande." : ""),
    liens: [{ url: "vie_scolaire.html", nom: "Ouvrir le personnel encadrant (Vie scolaire)" }] };
}

function _assistOffresInfo_(ss, sess, token, qn) {
  var mots = _assistMotsUtiles_(qn, ASSIST_VIDES_INFO).filter(function (w) { return !/^(offres?|annonces?|alternance|alternances|emploi|poste|postes|disponibles?|actives?|recentes?|nouvelles?|en|cours|il|ya)$/.test(w); });
  var r = _assistOutil_(ss, sess, token, "chercher_offres", { recherche: mots.join(" ") });
  if (r.erreur) return { texte: r.erreur };
  if (!r.nombre) return { texte: "Aucune offre active ne correspond à « " + mots.join(" ") + " ».", liens: [{ url: "offres.html", nom: "Ouvrir la Bourse aux offres" }] };
  var max = 10;
  return { texte: "**" + r.nombre + (r.nombre >= 30 ? "+" : "") + " offre" + (r.nombre > 1 ? "s" : "") + " active" + (r.nombre > 1 ? "s" : "") + "**" + (mots.length ? " pour « " + mots.join(" ") + " »" : "") + " (les plus récentes d'abord) :\n" +
    r.offres.slice(0, max).map(function (o) { return "- **" + (o.poste || "Poste ?") + "** — " + (o.entreprise || "?") + (o.lieu ? " · " + o.lieu : "") + " · " + o.date + " (" + (o.qualite || "À qualifier") + ")"; }).join("\n") +
    (r.nombre > max ? "\n… la suite dans la Bourse aux offres." : ""), liens: [{ url: "offres.html", nom: "Ouvrir la Bourse aux offres" }] };
}

function _assistChiffres_(ss, sess, token) {
  var c = _assistOutil_(ss, sess, token, "statistiques", {});
  if (!c || c.success === false || c.erreur) return { texte: "Chiffres indisponibles : " + ((c && (c.message || c.erreur)) || "accès refusé") + "." };
  var lib = { inscrits: "Inscrits", inscrits_avec_alternance: "dont avec alternance", preinscrits: "Pré-inscrits", preinscrits_avec_alternance: "dont avec alternance", prospects: "Prospects", sortis: "Sortis / alumni", partenaires: "Entreprises partenaires", offres: "Offres" };
  var l = Object.keys(c).map(function (k) { return "- " + (lib[k] || k) + " : **" + c[k] + "**"; });
  return { texte: "Chiffres clés du CRM aujourd'hui :\n" + l.join("\n"), liens: [{ url: "statistiques.html", nom: "Ouvrir les Statistiques" }] };
}

// Fiche express : étudiant, entreprise (ou contact d'entreprise), membre du personnel — selon les droits
function _assistFiche_(ss, sess, qn) {
  var mots = _assistMotsUtiles_(qn, ASSIST_VIDES_INFO).filter(function (w) { return !/^(etudiante?s?|eleves?|entreprises?|partenaires?|societes?|formateurs?|formatrices?|personnel|salarie|collegue|alternants?)$/.test(w); });
  if (!mots.length || mots.length > 5) return null;
  var corr = function (txt) { var t = " " + _assistNorm_(txt).replace(/[^a-z0-9]+/g, " ") + " "; return mots.every(function (w) { return t.indexOf(" " + w) !== -1; }); };
  var blocs = [], liens = [], refus = function (a) { return _droitsControle_(ss, sess, a, { _page: "assistant" }); };
  if (!refus("getDashboardData")) {
    var de = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    for (var i = 1; i < de.length && blocs.length < 6; i++) {
      var e = de[i]; if (!e[0] || !corr(e[2] + " " + e[3])) continue;
      blocs.push("**" + String(e[3] || "").trim() + " " + String(e[2] || "").trim().toUpperCase() + "** (étudiant)\n  " + [e[14], _assistCampus_(e[22]), e[20], e[13]].filter(String).join(" · ") +
        (e[21] ? "\n  Entreprise : " + e[21] : "") + "\n  " + [e[4], e[26], e[5]].filter(String).join(" · "));
      liens.push({ url: "dossier.html?id=" + encodeURIComponent(e[0]), nom: String(e[3] || "") + " " + String(e[2] || ""), type: "Étudiant" });
    }
  }
  if (!refus("getPartners")) {
    var p = getSheetSafe_(ss, "Partenariat").getDataRange().getValues(), ents = {}, ordre = [];
    for (var j = 1; j < p.length; j++) {
      var id = String(p[j][1] || "").trim(); if (!id) continue;
      if (!ents[id]) { ents[id] = { nom: String(p[j][2] || "").trim(), ville: String(p[j][12] || "").trim(), contacts: [], match: false }; ordre.push(id); }
      var nomC = (String(p[j][4] || "") + " " + String(p[j][3] || "")).trim();
      if (nomC) ents[id].contacts.push(nomC + (p[j][13] ? " (" + p[j][13] + ")" : "") + (String(p[j][14]) === "Oui" ? " — MA" : "") + ([p[j][6], p[j][5]].filter(String).length ? " : " + [p[j][6], p[j][5]].filter(String).join(" · ") : ""));
      if (corr(ents[id].nom) || (nomC && corr(nomC))) ents[id].match = true;
    }
    ordre.filter(function (k) { return ents[k].match; }).slice(0, 6).forEach(function (k) {
      var en = ents[k];
      blocs.push("**" + en.nom + "** (entreprise" + (en.ville ? ", " + en.ville : "") + ")" + (en.contacts.length ? "\n  " + en.contacts.slice(0, 4).join("\n  ") + (en.contacts.length > 4 ? "\n  … " + (en.contacts.length - 4) + " autre(s) contact(s)" : "") : "\n  (aucun contact)"));
      liens.push({ url: "dossier_partenaire.html?id=" + encodeURIComponent(k), nom: en.nom, type: "Entreprise" });
    });
  }
  if (!refus("getPersonnel")) {
    var ws; try { ws = getSheetSafe_(ss, "Adultes"); } catch (e2) { ws = getSheetSafe_(ss, "FORMATEURS"); }
    var da = ws.getDataRange().getValues();
    for (var a = 1; a < da.length && blocs.length < 10; a++) {
      if (!da[a][0] || !corr(da[a][1] + " " + da[a][2])) continue;
      blocs.push("**" + String(da[a][2] || "").trim() + " " + String(da[a][1] || "").trim().toUpperCase() + "** (personnel / formateur" + (da[a][10] ? ", sorti le " + _assistDateFr_(da[a][10]) : "") + ")" +
        (da[a][8] ? "\n  Matières : " + da[a][8] : "") + (da[a][14] ? "\n  Classes : " + String(da[a][14]).replace(/,/g, ", ") : "") + "\n  " + [da[a][4] || da[a][3], da[a][11]].filter(String).join(" · "));
    }
  }
  if (!blocs.length) return null;
  return { texte: blocs.length + " résultat" + (blocs.length > 1 ? "s" : "") + " pour « " + mots.join(" ") + " » :\n\n" + blocs.join("\n\n"), liens: liens.slice(0, 8) };
}


/* ═══════════ MOTEUR GOOGLE GEMINI (offre gratuite) — 18/12/2026 ═══════════
   Même boucle d'outils que Claude (mêmes contrôles de droits via doPostInner_, mêmes traces dans l'Historique),
   au format de l'API Gemini (generateContent : contents / parts / functionCall / functionResponse).
   Choix de la direction (18/12/2026), en connaissance de cause : sur l'offre gratuite, Google peut utiliser
   les questions et réponses pour améliorer ses produits (relecture humaine possible). Activer la facturation
   sur le projet Google fait passer à l'offre payante, sans cet usage. Réservé à l'équipe (jamais aux étudiants). */

// Historique : chaque moteur a son format. En cas de changement de moteur, on ne garde que les échanges en texte.
function _assistHistoConvertir_(msgs, cible) {
  if (!msgs.length) return msgs;
  var fmt = msgs.some(function (m) { return m && Array.isArray(m.parts); }) ? "gemini"
          : msgs.some(function (m) { return m && Array.isArray(m.content); }) ? "anthropic" : "mistral";
  if (fmt === cible) return msgs;
  var out = [];
  msgs.forEach(function (m) {
    if (!m || m.role === "tool" || m.role === "system") return;
    var blocs = Array.isArray(m.parts) ? m.parts : (Array.isArray(m.content) ? m.content : [{ type: "text", text: String(m.content || "") }]);
    var txt = blocs.filter(function (b) { return b && typeof b.text === "string" && !b.thought && (b.type === undefined || b.type === "text"); }).map(function (b) { return b.text; }).join("\n").trim();
    if (!txt) return;
    var role = (m.role === "model" || m.role === "assistant") ? "a" : "u";
    var prec = out[out.length - 1];
    if (prec && prec.r === role) prec.t += "\n" + txt; else out.push({ r: role, t: txt });
  });
  while (out.length && out[0].r !== "u") out.shift();
  return out.map(function (x) {
    if (cible === "gemini") return { role: x.r === "a" ? "model" : "user", parts: [{ text: x.t }] };
    if (cible === "mistral") return { role: x.r === "a" ? "assistant" : "user", content: x.t };
    return { role: x.r === "a" ? "assistant" : "user", content: [{ type: "text", text: x.t }] };
  });
}

function _assistSchemaGemini_(sch) {
  if (Array.isArray(sch)) return sch.map(_assistSchemaGemini_);
  if (!sch || typeof sch !== "object") return sch;
  var o = {};
  Object.keys(sch).forEach(function (k) { if (k !== "additionalProperties") o[k] = _assistSchemaGemini_(sch[k]); });
  return o;
}
function _assistOutilsGemini_() {
  return [{ functionDeclarations: ASSIST_OUTILS.map(function (t) {
    var d = { name: t.name, description: t.description };
    if (t.input_schema && t.input_schema.properties && Object.keys(t.input_schema.properties).length) d.parameters = _assistSchemaGemini_(t.input_schema);
    return d;
  }) }];
}

// Vitesse : la « réflexion » des modèles Gemini récents prend l'essentiel du temps de réponse. On la réduit au minimum
// (thinkingLevel pour Gemini 3 et les alias « latest », thinkingBudget 0 pour Gemini 2.5) ; si le modèle refuse le réglage, on réessaie sans.
var __ASSIST_GEM_SANS_REFLEXION__ = {}, __ASSIST_GEM_SECOURS__ = "";
function _assistReflexionGemini_(modele) {
  if (__ASSIST_GEM_SANS_REFLEXION__[modele]) return null;
  if (/2\.5-flash/.test(modele)) return { thinkingBudget: 0 };
  if (/gemini-3|latest/.test(modele)) return { thinkingLevel: "low" };
  return null;
}
function _assistAppelGemini_(cle, modele, contents) {
  var envoyer = function (reflexion) {
    var gc = { maxOutputTokens: 8192 };
    if (reflexion) gc.thinkingConfig = reflexion;
    return UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + encodeURIComponent(modele) + ":generateContent", {
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      headers: { "x-goog-api-key": cle },
      payload: JSON.stringify({ systemInstruction: { parts: [{ text: ASSIST_SYSTEME }] }, contents: contents,
        tools: _assistOutilsGemini_(), generationConfig: gc })
    });
  };
  var refl = _assistReflexionGemini_(modele), rep = envoyer(refl);
  if (refl && rep.getResponseCode() === 400 && /think/i.test(rep.getContentText())) { __ASSIST_GEM_SANS_REFLEXION__[modele] = true; rep = envoyer(null); }
  // Surcharge passagère chez Google (503 / 500) : 2 nouvelles tentatives espacées, puis le modèle « Flash-Lite » en secours
  for (var essai = 1; essai <= 2 && rep.getResponseCode() >= 500; essai++) { Utilities.sleep(1500 * essai); rep = envoyer(_assistReflexionGemini_(modele)); }
  if (rep.getResponseCode() >= 500 && modele !== "gemini-flash-lite-latest") {
    var modeleInit = modele; modele = "gemini-flash-lite-latest";
    rep = envoyer(_assistReflexionGemini_(modele));
    if (rep.getResponseCode() === 200) __ASSIST_GEM_SECOURS__ = modele + " (au lieu de " + modeleInit + ", surchargé)";
  }
  var code = rep.getResponseCode(), corps = {};
  try { corps = JSON.parse(rep.getContentText()); } catch (e) {}
  if (code !== 200) {
    var brut = (corps.error && corps.error.message) || rep.getContentText().slice(0, 300) || "";
    var m = "Google a répondu HTTP " + code + (corps.error && corps.error.status ? " " + corps.error.status : "") + " : " + brut;
    if (code === 429) m = "quota gratuit Gemini atteint (limite par minute ou par jour), réessayez plus tard. Détail Google : " + brut;
    else if (code >= 500) m = "service Gemini momentanément indisponible, réessayez dans une minute. Détail Google : " + brut;
    _assistCompter_("gemini", 0, true);
    throw new Error(m);
  }
  var um = corps.usageMetadata || {};
  _assistCompter_("gemini", (Number(um.promptTokenCount) || 0) + (Number(um.candidatesTokenCount) || 0) + (Number(um.thoughtsTokenCount) || 0), false);
  return corps;
}

function _assistQuestionGemini_(ss, sess, p, props, cle, texte, q) {
  var modele = _assistModele_(props);
  var contents = _assistHistoConvertir_(Array.isArray(p.messages) ? p.messages.slice() : [], "gemini");
  if (contents.length > 60) return createJsonResponse_({ success: false, message: "Conversation trop longue : démarrez une nouvelle conversation." });
  contents.push({ role: "user", parts: [{ text: texte }] });
  logAction_(sess.nom, sess.role, "Action", "Assistant IA — Question", "", "[Gemini] " + texte.slice(0, 300));
  var entree = 0, sortie = 0, outilsUtilises = [], fin = "", parts = [], t0 = Date.now();
  __ASSIST_FICHIERS__ = [];
  try {
    for (var tour = 0; tour <= ASSIST_MAX_TOURS; tour++) {
      if (Date.now() - t0 > 90000) { fin = "TEMPS"; break; }   // garde-fou : réponse en moins de ~1 min 30
      var rep = _assistAppelGemini_(cle, modele, contents);
      var um = rep.usageMetadata || {};
      entree += Number(um.promptTokenCount) || 0;
      sortie += (Number(um.candidatesTokenCount) || 0) + (Number(um.thoughtsTokenCount) || 0);
      var cand = (rep.candidates || [])[0];
      if (!cand || !cand.content) { fin = (cand && cand.finishReason) || (rep.promptFeedback && rep.promptFeedback.blockReason) || "VIDE"; parts = []; break; }
      fin = cand.finishReason || "";
      parts = cand.content.parts || [];
      contents.push({ role: "model", parts: parts });   // renvoyé tel quel (signatures de réflexion comprises)
      var appels = parts.filter(function (x) { return x.functionCall; });
      if (!appels.length || tour === ASSIST_MAX_TOURS) break;
      var reponses = appels.map(function (x) {
        var fc = x.functionCall, inp = fc.args || {}, res, err = false;
        try { res = _assistOutil_(ss, sess, p.sessionToken, fc.name, inp); }
        catch (eO) { res = { erreur: String(eO.message || eO) }; err = true; }
        if (res && (res.erreur || res.success === false)) err = true;
        outilsUtilises.push(fc.name);
        var ecriture = /^(ajouter|programmer)/.test(fc.name);
        logAction_(sess.nom, sess.role, ecriture ? "Création" : "Consultation", "Assistant IA — " + (ecriture ? "Écriture" : "Outil"), String(inp.id || ""),
          "[Gemini] " + fc.name + " " + JSON.stringify(inp).slice(0, 250) + (err ? " → refus/erreur : " + String((res && (res.erreur || res.message)) || "").slice(0, 120) : ""));
        var fr = { name: fc.name, response: err ? { erreur: _assistTronquer_(res) } : { resultat: _assistTronquer_(res) } };
        if (fc.id) fr.id = fc.id;
        return { functionResponse: fr };
      });
      contents.push({ role: "user", parts: reponses });
    }
  } catch (e) {
    _assistAjouterConso_(ss, sess.ref, sess.nom, entree, sortie);
    logAction_(sess.nom, sess.role, "Action", "Assistant IA — Erreur", "", "[Gemini] " + String(e.message || e).slice(0, 200));
    return createJsonResponse_({ success: false, message: "Assistant indisponible : " + (e.message || e) });
  }
  _assistAjouterConso_(ss, sess.ref, sess.nom, entree, sortie);
  var txt = parts.filter(function (x) { return typeof x.text === "string" && !x.thought; }).map(function (x) { return x.text; }).join("\n").trim();
  if (fin === "TEMPS") txt = (txt ? txt + "\n\n" : "") + "(La recherche a pris trop de temps : précisez la demande.)";
  else if (/SAFETY|BLOCKLIST|PROHIBITED|SPII|RECITATION/.test(fin)) txt = "Je ne peux pas répondre à cette demande.";
  else if (parts.some(function (x) { return x.functionCall; })) txt = (txt ? txt + "\n\n" : "") + "(J'ai atteint la limite d'étapes pour cette question : reformulez ou précisez la demande.)";
  else if (!txt) txt = "(pas de réponse)";
  logAction_(sess.nom, sess.role, "Action", "Assistant IA — Réponse", "", "[Gemini] " + (entree + sortie) + " jetons · " + Math.round((Date.now() - t0) / 100) / 10 + " s IA (" + (tour + 1) + " appel(s) " + modele + (__ASSIST_GEM_SECOURS__ ? ", secours " + __ASSIST_GEM_SECOURS__ : "") + "), " + Math.round((t0 - __ASSIST_T0__) / 100) / 10 + " s de recherche dans le CRM avant" + (outilsUtilises.length ? " · outils : " + outilsUtilises.join(", ") : "") + " · " + txt.slice(0, 200));
  var c2 = _assistConso_(ss, sess.ref);
  var maitreG = PARAM_MASTER_EMAILS.indexOf(String(sess.email || "").toLowerCase()) !== -1;
  return createJsonResponse_({ success: true, texte: txt, messages: contents, jetons: entree + sortie, utilises: c2.entree + c2.sortie, quota: q, fichiers: __ASSIST_FICHIERS__, equipe: maitreG ? _assistEquipe_(props) : null });
}


/* ═══════════ COMPTEUR DE JETONS DE L'ÉQUIPE — 18/12/2026 ═══════════
   Chaque appel au moteur d'IA (une question peut en faire plusieurs : un par étape d'outil) est compté
   par moteur, à la minute, au jour et au mois (propriété ASSIST_COMPTEUR). Les refus du moteur (quota atteint,
   clé invalide…) sont comptés à part. Affiché dans Paramètres et, pour le compte maître, dans la bulle. */
function _assistCompter_(four, jetons, refus) {
  var lock = LockService.getScriptLock(), ok = false;
  try { ok = lock.tryLock(3000); } catch (e) {}
  try {
    var props = PropertiesService.getScriptProperties(), c = {};
    try { c = JSON.parse(props.getProperty("ASSIST_COMPTEUR") || "{}"); } catch (e) { c = {}; }
    var tz = Session.getScriptTimeZone(), maint = new Date();
    var j = Utilities.formatDate(maint, tz, "yyyy-MM-dd"), m = Utilities.formatDate(maint, tz, "yyyy-MM"), mn = Math.floor(maint.getTime() / 60000);
    if (c.jour !== j) { c.jour = j; c.j = {}; }
    if (c.mois !== m) { c.mois = m; c.m = {}; }
    if (c.min !== mn) { c.min = mn; c.mn = {}; }
    [c.j, c.m, c.mn].forEach(function (o) {
      var x = o[four] = o[four] || { appels: 0, jetons: 0, refus: 0 };
      if (refus) x.refus++; else { x.appels++; x.jetons += Number(jetons) || 0; }
    });
    if (refus) c.dernierRefus = { four: four, quand: Utilities.formatDate(maint, tz, "dd/MM/yyyy HH:mm") };
    props.setProperty("ASSIST_COMPTEUR", JSON.stringify(c));
  } catch (e) {} finally { if (ok) try { lock.releaseLock(); } catch (e2) {} }
}
function _assistCompteurLire_(props) {
  var c = {};
  try { c = JSON.parse(props.getProperty("ASSIST_COMPTEUR") || "{}"); } catch (e) {}
  var tz = Session.getScriptTimeZone(), maint = new Date();
  if (c.jour !== Utilities.formatDate(maint, tz, "yyyy-MM-dd")) c.j = {};
  if (c.mois !== Utilities.formatDate(maint, tz, "yyyy-MM")) c.m = {};
  if (c.min !== Math.floor(maint.getTime() / 60000)) c.mn = {};
  return { jour: c.j || {}, mois: c.m || {}, minute: c.mn || {}, dernierRefus: c.dernierRefus || null };
}
function _assistEquipe_(props) {
  var four = _assistFournisseur_(props), c = _assistCompteurLire_(props), z = { appels: 0, jetons: 0, refus: 0 };
  return { four: four, jour: c.jour[four] || z, mois: c.mois[four] || z, limiteJour: Number(props.getProperty("ASSIST_LIMITE_JOUR")) || 0 };
}


/* ═══════════ MOTEUR MISTRAL AI (offre gratuite « Experiment ») — 18/12/2026 ═══════════
   Entreprise française, serveurs en Europe. API compatible « chat completions » avec appels d'outils.
   Même boucle que Claude et Gemini : mêmes outils, mêmes droits (doPostInner_), mêmes traces dans l'Historique,
   même compteur. Choix de la direction : moteur 100 % gratuit. Réservé à l'équipe (jamais aux étudiants). */
var ASSIST_MISTRAL_URL = "https://api.mistral.ai/v1";

function _assistConfigMistral_(p, props, sess) {
  if (p.cleMistral !== undefined && String(p.cleMistral).trim()) {
    var k = String(p.cleMistral).replace(/\s+/g, "");
    if (k.length < 20 || k.length > 300) return createJsonResponse_({ success: false, message: "Clé Mistral incomplète : recopiez-la entière depuis console.mistral.ai › API Keys." });
    var t = UrlFetchApp.fetch(ASSIST_MISTRAL_URL + "/models", { method: "get", muteHttpExceptions: true, headers: { Authorization: "Bearer " + k } });
    if (t.getResponseCode() !== 200) {
      logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Configuration", "", "Clé API Mistral refusée (HTTP " + t.getResponseCode() + ")");
      return createJsonResponse_({ success: false, message: "Mistral refuse cette clé (HTTP " + t.getResponseCode() + ") : " + t.getContentText().slice(0, 200) + ". Une clé toute neuve peut mettre quelques minutes à être active." });
    }
    props.setProperty("MISTRAL_API_KEY", k);
    logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Configuration", "", "Clé API Mistral enregistrée (…" + k.slice(-4) + ")");
  }
  if (p.supprimerCleMistral) { props.deleteProperty("MISTRAL_API_KEY"); logAction_(sess.nom, sess.role, "Suppression", "Assistant IA — Configuration", "", "Clé API Mistral supprimée"); }
  if (p.modeleMistral !== undefined) {
    var mm = String(p.modeleMistral).trim();
    if (mm && !/^[a-z0-9.\-]+$/i.test(mm)) return createJsonResponse_({ success: false, message: "Nom de modèle invalide." });
    if (mm) props.setProperty("MISTRAL_MODELE", mm); else props.deleteProperty("MISTRAL_MODELE");
    logAction_(sess.nom, sess.role, "Modification", "Assistant IA — Configuration", "", "Modèle Mistral : " + (mm || ASSIST_MISTRAL_DEFAUT + " (défaut)"));
  }
  if (p.testerMistral) {
    var kT = props.getProperty("MISTRAL_API_KEY") || "", modT = props.getProperty("MISTRAL_MODELE") || ASSIST_MISTRAL_DEFAUT;
    if (!kT) return createJsonResponse_({ success: false, message: "Aucune clé Mistral enregistrée." });
    var lignes = [];
    [modT, "mistral-small-latest", "mistral-medium-latest"].filter(function (x, i, a) { return a.indexOf(x) === i; }).forEach(function (mo, i) {
      if (i) Utilities.sleep(1200);   // offre gratuite : environ 1 requête par seconde
      var r = UrlFetchApp.fetch(ASSIST_MISTRAL_URL + "/chat/completions", { method: "post", contentType: "application/json", muteHttpExceptions: true,
        headers: { Authorization: "Bearer " + kT }, payload: JSON.stringify({ model: mo, max_tokens: 20, messages: [{ role: "user", content: "Réponds seulement : OK" }] }) });
      _assistNoterLimites_("mistral", r);
      var c = r.getResponseCode(), b = {}; try { b = JSON.parse(r.getContentText()); } catch (e) {}
      lignes.push({ modele: mo, http: c, ok: c === 200, message: c === 200 ? "OK" : String(b.message || (b.error && b.error.message) || r.getContentText()).slice(0, 300) });
    });
    logAction_(sess.nom, sess.role, "Consultation", "Assistant IA — Configuration", "", "Test Mistral : " + lignes.map(function (l) { return l.modele + "=" + l.http; }).join(", "));
    return createJsonResponse_({ success: true, test: lignes });
  }
  return null;
}

function _assistOutilsMistral_() {
  return ASSIST_OUTILS.map(function (t) { return { type: "function", function: { name: t.name, description: t.description, parameters: t.input_schema || { type: "object", properties: {} } } }; });
}

function _assistAppelMistral_(cle, modele, messages) {
  var corpsReq = JSON.stringify({ model: modele, max_tokens: 4000, tool_choice: "auto", tools: _assistOutilsMistral_(),
    messages: [{ role: "system", content: ASSIST_SYSTEME }].concat(messages) });
  var rep = null, code = 0;
  for (var essai = 0; essai < 3; essai++) {   // offre gratuite : débit limité, on patiente un peu avant d'abandonner
    rep = UrlFetchApp.fetch(ASSIST_MISTRAL_URL + "/chat/completions", { method: "post", contentType: "application/json", muteHttpExceptions: true,
      headers: { Authorization: "Bearer " + cle }, payload: corpsReq });
    code = rep.getResponseCode();
    _assistNoterLimites_("mistral", rep);
    if (code !== 429) break;
    Utilities.sleep(1500 * (essai + 1));
  }
  var corps = {};
  try { corps = JSON.parse(rep.getContentText()); } catch (e) {}
  if (code !== 200) {
    var brut = String(corps.message || (corps.error && corps.error.message) || rep.getContentText().slice(0, 300));
    var m = "Mistral a répondu HTTP " + code + " : " + brut;
    if (code === 401) m = "clé API Mistral invalide (à corriger dans Paramètres). Détail : " + brut;
    else if (code === 429) m = "limite de l'offre gratuite Mistral atteinte, réessayez dans un instant. Détail : " + brut;
    else if (code >= 500) m = "service Mistral momentanément indisponible, réessayez dans une minute.";
    _assistCompter_("mistral", 0, true);
    throw new Error(m);
  }
  var u = corps.usage || {};
  _assistCompter_("mistral", (Number(u.prompt_tokens) || 0) + (Number(u.completion_tokens) || 0), false);
  return corps;
}

function _assistQuestionMistral_(ss, sess, p, props, cle, texte, q) {
  var modele = _assistModele_(props);
  var messages = _assistHistoConvertir_(Array.isArray(p.messages) ? p.messages.slice() : [], "mistral");
  if (messages.length > 60) return createJsonResponse_({ success: false, message: "Conversation trop longue : démarrez une nouvelle conversation." });
  messages.push({ role: "user", content: texte });
  logAction_(sess.nom, sess.role, "Action", "Assistant IA — Question", "", "[Mistral] " + texte.slice(0, 300));
  var entree = 0, sortie = 0, outilsUtilises = [], fin = "", msg = null, t0 = Date.now();
  __ASSIST_FICHIERS__ = [];
  try {
    for (var tour = 0; tour <= ASSIST_MAX_TOURS; tour++) {
      if (Date.now() - t0 > 240000) { fin = "TEMPS"; break; }
      if (tour) Utilities.sleep(1100);   // offre gratuite : environ 1 requête par seconde
      var rep = _assistAppelMistral_(cle, modele, messages);
      var u = rep.usage || {};
      entree += Number(u.prompt_tokens) || 0; sortie += Number(u.completion_tokens) || 0;
      var ch = (rep.choices || [])[0] || {};
      msg = ch.message || { role: "assistant", content: "" };
      fin = ch.finish_reason || "";
      var aGarder = { role: "assistant", content: typeof msg.content === "string" ? msg.content : (msg.content ? JSON.stringify(msg.content) : "") };
      if (msg.tool_calls && msg.tool_calls.length) aGarder.tool_calls = msg.tool_calls;
      messages.push(aGarder);
      if (!aGarder.tool_calls || tour === ASSIST_MAX_TOURS) break;
      aGarder.tool_calls.forEach(function (tc) {
        var nom = tc.function && tc.function.name, inp = {}, res, err = false;
        try { inp = JSON.parse((tc.function && tc.function.arguments) || "{}") || {}; } catch (eJ) { inp = {}; }
        try { res = _assistOutil_(ss, sess, p.sessionToken, nom, inp); }
        catch (eO) { res = { erreur: String(eO.message || eO) }; err = true; }
        if (res && (res.erreur || res.success === false)) err = true;
        outilsUtilises.push(nom);
        var ecriture = /^(ajouter|programmer)/.test(nom);
        logAction_(sess.nom, sess.role, ecriture ? "Création" : "Consultation", "Assistant IA — " + (ecriture ? "Écriture" : "Outil"), String(inp.id || ""),
          "[Mistral] " + nom + " " + JSON.stringify(inp).slice(0, 250) + (err ? " → refus/erreur : " + String((res && (res.erreur || res.message)) || "").slice(0, 120) : ""));
        messages.push({ role: "tool", tool_call_id: tc.id, name: nom, content: (err ? "ERREUR : " : "") + _assistTronquer_(res) });
      });
    }
  } catch (e) {
    _assistAjouterConso_(ss, sess.ref, sess.nom, entree, sortie);
    logAction_(sess.nom, sess.role, "Action", "Assistant IA — Erreur", "", "[Mistral] " + String(e.message || e).slice(0, 300));
    return createJsonResponse_({ success: false, message: "Assistant indisponible : " + (e.message || e) });
  }
  _assistAjouterConso_(ss, sess.ref, sess.nom, entree, sortie);
  var txt = msg && typeof msg.content === "string" ? msg.content.trim() : "";
  if (fin === "TEMPS") txt = (txt ? txt + "\n\n" : "") + "(La recherche a pris trop de temps : précisez la demande.)";
  else if (msg && msg.tool_calls && msg.tool_calls.length) txt = (txt ? txt + "\n\n" : "") + "(J'ai atteint la limite d'étapes pour cette question : reformulez ou précisez la demande.)";
  else if (!txt) txt = "(pas de réponse)";
  logAction_(sess.nom, sess.role, "Action", "Assistant IA — Réponse", "", "[Mistral] " + (entree + sortie) + " jetons" + (outilsUtilises.length ? " · outils : " + outilsUtilises.join(", ") : "") + " · " + txt.slice(0, 200));
  var c2 = _assistConso_(ss, sess.ref), maitreM = PARAM_MASTER_EMAILS.indexOf(String(sess.email || "").toLowerCase()) !== -1;
  return createJsonResponse_({ success: true, texte: txt, messages: messages, jetons: entree + sortie, utilises: c2.entree + c2.sortie, quota: q, fichiers: __ASSIST_FICHIERS__, equipe: maitreM ? _assistEquipe_(props) : null });
}


/* Limites imposées par la plateforme d'IA à la clé : lues dans les en-têtes « ratelimit » renvoyés à chaque réponse
   (Mistral et Anthropic en envoient ; Google Gemini n'en envoie pas). Dernière lecture gardée par moteur. */
function _assistNoterLimites_(four, rep) {
  try {
    var h = rep.getAllHeaders ? rep.getAllHeaders() : rep.getHeaders(), garde = {};
    Object.keys(h || {}).forEach(function (k) { if (/ratelimit|retry-after/i.test(k)) garde[k.toLowerCase()] = String(h[k]); });
    if (!Object.keys(garde).length) return;
    var props = PropertiesService.getScriptProperties(), tout = {};
    try { tout = JSON.parse(props.getProperty("ASSIST_LIMITES") || "{}"); } catch (e) {}
    tout[four] = { quand: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"), h: garde };
    props.setProperty("ASSIST_LIMITES", JSON.stringify(tout));
  } catch (e) {}
}
function _assistLimitesLire_(props) { try { return JSON.parse(props.getProperty("ASSIST_LIMITES") || "{}"); } catch (e) { return {}; } }

var __ASSIST_T0__ = Date.now();


/* ═══════════ NOTES D'EXAMENS OFFICIELS (mode gratuit + outil IA) — 18/12/2026 ═══════════
   Lecture par l'action getNotes (droit Vie scolaire › Notes, contrôlé par doPostInner_ comme sur la page).
   Notes de l'année choisie (la plus récente par défaut), moyenne de l'année pondérée par les coefficients saisis. */
function _assistNotesData_(token, o) {
  var dip = String(o.diplome || "").toUpperCase().indexOf("DSCG") !== -1 ? "DSCG" : /DCG/i.test(o.diplome) ? "DCG" : "BTS CG";
  var r = _assistAction_(token, "getNotes", { diplome: dip });
  if (!r || r.success === false) return { erreur: (r && r.message) || "Accès aux notes refusé." };
  var notes = (r.data || []).filter(function (n) { return n.annee; });
  // Le filtre « diplôme » côté serveur accepte « DCG » dans « DSCG » : on écarte le DSCG quand on demande le DCG
  if (dip === "DCG") notes = notes.filter(function (n) { return !/DSCG/i.test(n.classe); });
  var annees = notes.map(function (n) { return n.annee; }).filter(function (a, i, t) { return t.indexOf(a) === i; }).sort();
  var annee = o.annee && annees.indexOf(String(o.annee)) !== -1 ? String(o.annee) : annees[annees.length - 1];
  if (!annee) return { diplome: dip, annee: "", annees: [], etudiants: [], message: "Aucune note saisie pour ce diplôme." };
  notes = notes.filter(function (n) { return n.annee === annee; });
  var ueFiltre = String(o.ue || "").trim(), ueNum = (ueFiltre.match(/\d+/) || [])[0], ueTxt = _assistNorm_(ueFiltre.replace(/\bue\b|\d+/gi, "")).trim();
  var matOk = function (m) {
    if (!ueFiltre) return true;
    var mn = _assistNorm_(m).replace(/\s+/g, "");
    if (ueNum) return new RegExp("^ue0?" + ueNum + "(?!\\d)").test(mn);
    return ueTxt && _assistNorm_(m).indexOf(ueTxt) !== -1;
  };
  var min = o.note_min === undefined || o.note_min === null || o.note_min === "" ? null : Number(o.note_min);
  var max = o.note_max === undefined || o.note_max === null || o.note_max === "" ? null : Number(o.note_max);
  var dansSeuil = function (v) { return (min === null || v >= min) && (max === null || v < max); };
  var parEtu = {};
  notes.forEach(function (n) {
    if (n.note === null || n.note === "NE" || isNaN(Number(n.note))) return;
    var k = n.idEtu || n.nomPrenom, e = parEtu[k] = parEtu[k] || { nom: n.nomPrenom, classe: n.classe, notes: [], pts: 0, coefs: 0 };
    var c = Number(n.coeff) > 0 ? Number(n.coeff) : 1;
    e.pts += Number(n.note) * c; e.coefs += c;
    e.notes.push({ ue: n.matiere, note: Math.round(Number(n.note) * 100) / 100, ok: matOk(n.matiere) });
  });
  var etus = Object.keys(parEtu).map(function (k) {
    var e = parEtu[k], cibles = e.notes.filter(function (x) { return x.ok; });
    return { nom: e.nom, classe: e.classe, moyenne: e.coefs ? Math.round(e.pts / e.coefs * 100) / 100 : null, nbUE: e.notes.length,
      notes: cibles.map(function (x) { return x.ue + " : " + x.note; }), valeur: ueFiltre ? (cibles.length ? Math.max.apply(null, cibles.map(function (x) { return x.note; })) : null) : null };
  });
  if (ueFiltre) etus = etus.filter(function (e) { return e.valeur !== null; });
  var total = etus.length;
  etus = etus.filter(function (e) { var v = ueFiltre ? e.valeur : e.moyenne; return v !== null && dansSeuil(v); });
  etus.sort(function (a, b) { return (ueFiltre ? b.valeur - a.valeur : b.moyenne - a.moyenne) || a.nom.localeCompare(b.nom, "fr"); });
  return { diplome: dip, annee: annee, annees: annees, ue: ueFiltre, seuil: { min: min, max: max }, total: total, nombre: etus.length, etudiants: etus.slice(0, 120) };
}

function _assistNotes_(token, qn) {
  var o = { diplome: /\bdscg\b/.test(qn) ? "DSCG" : /\bdcg\b/.test(qn) ? "DCG" : "BTS CG" };
  var an = qn.match(/(20\d\d)\s*[-\/ ]\s*(20\d\d)/); if (an) o.annee = an[1] + "-" + an[2];
  var ue = qn.match(/\bue ?(\d{1,2})\b/); if (ue) o.ue = ue[1];
  var mMin = qn.match(/(plus de|au moins|superieure? (a|ou egale a)|>=?|≥|au.dessus de|a partir de)\s*(\d+(?:[.,]\d+)?)/);
  var mMax = qn.match(/(moins de|inferieure? a|<|en dessous de|au.dessous de)\s*(\d+(?:[.,]\d+)?)/);
  if (mMin) o.note_min = Number(mMin[3].replace(",", "."));
  if (mMax) o.note_max = Number(mMax[2].replace(",", "."));
  if (!mMin && !mMax && /\b(admis|recus|reussi|reussite)\b/.test(qn)) o.note_min = 10;
  if (!mMin && !mMax && /\brecales?\b/.test(qn)) o.note_max = 10;
  var r = _assistNotesData_(token, o);
  var lien = [{ url: "vie_scolaire.html", label: "Ouvrir Vie scolaire › Notes examens" }];
  if (r.erreur) return { texte: r.erreur, liens: [] };
  if (!r.annee) return { texte: "Aucune note d'examen saisie pour le " + r.diplome + ".", liens: lien };
  var seuil = (r.seuil.min !== null ? "≥ " + r.seuil.min + "/20" : "") + (r.seuil.min !== null && r.seuil.max !== null ? " et " : "") + (r.seuil.max !== null ? "< " + r.seuil.max + "/20" : "");
  var quoi = r.ue ? "note à l'UE " + r.ue : "moyenne de l'année";
  var tete = "**" + r.diplome + " — " + r.annee + "** · " + quoi + (seuil ? " " + seuil : "") + " : **" + r.nombre + " étudiant" + (r.nombre > 1 ? "s" : "") + "** sur " + r.total + ".";
  if (!o.annee && r.annees.length > 1) tete += "\n(Année la plus récente avec des notes ; autres années : " + r.annees.slice(0, -1).reverse().join(", ") + ".)";
  var lignes = r.etudiants.slice(0, 40).map(function (e) {
    return "- **" + e.nom + "** (" + (e.classe || "?") + ") — " + (r.ue ? e.notes.join(", ") : "moyenne " + String(e.moyenne).replace(".", ",") + "/20 sur " + e.nbUE + " UE");
  });
  var fin = r.nombre > 40 ? "\n… et " + (r.nombre - 40) + " autre(s) : la liste complète est dans Vie scolaire › Notes examens." : "";
  var note = r.ue ? "" : "\n\n_Moyenne des UE passées cette année-là, pondérée par les coefficients saisis (hors « NE »)._";
  return { texte: tete + (lignes.length ? "\n" + lignes.join("\n") : "") + fin + note, liens: lien };
}
