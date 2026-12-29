// =========================================================================
// UNICITÉ DES FICHES GOOGLE CONTACTS (demande direction 2026-11-25)
// =========================================================================
// Règle : UNE seule fiche Google Contacts par personne du CRM (étudiant, MA, formateur,
// encadrant) et UN seul numéro par fiche — le numéro de la personne tel qu'il figure
// dans le CRM. Plusieurs fiches au même nom, ou plusieurs numéros sur une fiche, font
// que le téléphone / WhatsApp mélange les identités.
//
// 1. sc2PersonnesCrm_      : liste CRM consolidée (une entrée par personne réelle : lignes
//                           ETUDIANTS en double, MA saisi 2 fois, ex-étudiant devenu MA…),
//                           et un numéro ne peut appartenir qu'à UNE personne.
// 2. sc2PlanUnicite_       : compare les fiches Google d'un compte à cette liste →
//                           fiche retenue par personne, doublons, numéros à corriger,
//                           numéros CRM qui traînent sur d'autres fiches.
// 3. sc2AppliquerUnicite_  : met le plan en œuvre (doublons → corbeille Google Contacts,
//                           récupérables 30 jours ; PATCH limité au champ téléphone).
// La synchro de 2 h (synchroniserTousLesContacts2) applique ce plan avant chaque compte,
// puis réécrit la fiche retenue (nom, prénom, entreprise, tuteur, libellés…).
// Les fiches de diffusion HECG_* / FORM-* (mail @hecg.fr seul, jamais de téléphone) sont
// tenues à part — voir sc2ExtractGroupesDiffusion_.

var SC2_SUPPR_MAX_AUTO = 300;
var SC2_CHAMPS_RESTAURES = ['names', 'nicknames', 'phoneNumbers', 'emailAddresses', 'organizations', 'addresses', 'memberships', 'userDefined', 'relations', 'biographies', 'birthdays', 'urls', 'events', 'imClients', 'occupations'];
var SC2_CHAMPS_LECTURE = SC2_CHAMPS_RESTAURES.join(',');
var SC2_DERNIER_BILAN = null;   // au-delà, la synchro de nuit n'efface rien (contrôle manuel dans Pilotage Workspace)

function sc2NomF_(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
function sc2CleTel_(v) { return sc2PhoneKey_(sc2FormatPhone_(v) || v); }   // « 06 12… » = « +33 6 12… »
function sc2Tel1_(c) { var p = (c.phones || (c.phone ? [c.phone] : [])).filter(Boolean); return p.length ? sc2CleTel_(p[0]) : ''; }
function sc2TelVal_(c) { var p = (c.phones || (c.phone ? [c.phone] : [])).filter(Boolean); return p.length ? p[0] : ''; }
function sc2Mails_(c) { return (c.emails || []).map(function (e) { return String(e).trim().toLowerCase(); }).filter(Boolean); }
function sc2NomAff_(c) { return ((c.prenom || '') + ' ' + (c.nom || '')).trim() || c.entreprise || '?'; }
function sc2Cat_(c) { return c._cat === 'etu' ? 'Étudiant' : c._cat === 'part' ? 'Entreprise / MA' : 'Formateur / encadrant'; }

// Plus petit = prioritaire pour porter la fiche (et le numéro en cas de numéro partagé).
function sc2Priorite_(c) {
  var l = (c.labels || [c.label])[0];
  if (c._cat === 'etu') return l === 'Étudiant Inscrit' ? 0 : l === 'Étudiant Préinscrit' ? 1 : l === 'Prospect' ? 6 : 7;
  if (c._cat === 'perso') return (l === 'Formateurs' || l === 'Encadrants') ? 2 : 8;
  return 3;
}

function sc2MemePersonne_(a, b) {
  var ta = sc2Tel1_(a), tb = sc2Tel1_(b);
  if (ta && ta === tb) return true;
  var mb = sc2Mails_(b);
  if (sc2Mails_(a).some(function (x) { return mb.indexOf(x) >= 0; })) return true;
  if (a._cat !== b._cat) return false;                      // ex. étudiant et MA homonymes sans n° ni mail commun
  if (a._cat === 'etu' || a._cat === 'perso') return true;  // même nom + prénom dans la même feuille = même personne
  // Partenariat : homonymes distincts seulement si numéros ET entreprises diffèrent
  return !(ta && tb && ta !== tb && sc2NomF_(a.entreprise) !== sc2NomF_(b.entreprise));
}

function sc2Fusionner_(g) {
  g.sort(function (a, b) { return sc2Priorite_(a) - sc2Priorite_(b) || b._rang - a._rang; });
  var base = g[0];
  base._ids = g.map(function (x) { return x._cat + ':' + x.id; });
  if (g.length === 1) return base;
  var m = Object.assign({}, base), labels = new Set((base.labels || [base.label]).filter(Boolean)), vues = {};
  vues[base._cat] = 1;
  g.slice(1).forEach(function (x) {   // libellés d'une AUTRE feuille seulement (jamais « Sorti » + « Inscrit » à la fois)
    if (vues[x._cat]) return; vues[x._cat] = 1;
    (x.labels || [x.label]).forEach(function (l) { if (l) labels.add(l); });
  });
  m.labels = Array.from(labels); delete m.label;
  if (!sc2Tel1_(m)) { var t = g.filter(function (x) { return sc2Tel1_(x); })[0]; m.phones = t ? [sc2TelVal_(t)] : []; }
  if (!sc2Mails_(m).length) { var e = g.filter(function (x) { return sc2Mails_(x).length; })[0]; if (e) m.emails = e.emails.slice(0, 1); }
  if (!m.entreprise) { var en = g.filter(function (x) { return x.entreprise; })[0]; if (en) m.entreprise = en.entreprise; }
  if (!m.contactEnt) { var ce = g.filter(function (x) { return x.contactEnt; })[0]; if (ce) m.contactEnt = ce.contactEnt; }
  m._ids = base._ids;
  var etus = new Set(); g.forEach(function (x) { (x.etudiants || []).forEach(function (n) { etus.add(n); }); });
  if (etus.size) m.etudiants = Array.from(etus);
  m._fusion = g.map(function (x) { return sc2Cat_(x) + (x._cat === 'etu' ? ' (' + ((x.labels || [])[0] || '') + ')' : x.entreprise ? ' (' + x.entreprise + ')' : ''); });
  return m;
}

// Liste CRM consolidée + rapport (fusions, numéros partagés). Remplit SC2_TELS_CRM.
function sc2PersonnesCrm_(ss, opts) {
  opts = opts || {};
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var tous = [];
  sc2ExtractEtudiants_(ss).forEach(function (c, i) { c._cat = 'etu'; c._rang = i; tous.push(c); });
  sc2ExtractPartenaires_(ss).forEach(function (c, i) { c._cat = 'part'; c._rang = i; tous.push(c); });
  sc2ExtractPersonnel_(ss).forEach(function (c, i) { c._cat = 'perso'; c._rang = i; tous.push(c); });
  tous = tous.filter(function (c) { return sc2Tel1_(c) || c.entreprise || c.nom || c.prenom; });

  var parent = new Map();
  tous.forEach(function (c) { parent.set(c, c); });
  function racine(c) { while (parent.get(c) !== c) c = parent.get(c); return c; }
  var parNk = {};
  tous.forEach(function (c) { var k = sc2NameKey_(c.nom, c.prenom); if (k && sc2NomF_(c.nom) && sc2NomF_(c.prenom)) (parNk[k] = parNk[k] || []).push(c); });
  Object.keys(parNk).forEach(function (k) {
    var g = parNk[k];
    for (var i = 0; i < g.length; i++) for (var j = i + 1; j < g.length; j++) {
      if (sc2MemePersonne_(g[i], g[j])) { var a = racine(g[i]), b = racine(g[j]); if (a !== b) parent.set(b, a); }
    }
  });
  var groupes = new Map();
  tous.forEach(function (c) { var r = racine(c); if (!groupes.has(r)) groupes.set(r, []); groupes.get(r).push(c); });

  var personnes = [], fusions = [];
  groupes.forEach(function (g) { var m = sc2Fusionner_(g); if (g.length > 1) fusions.push({ nom: sc2NomAff_(m), sources: m._fusion }); personnes.push(m); });

  // Règle des libellés (demande direction 2026-11-27) : tout libellé « HECG… » (HECG_<classe>, HECG_Formateurs,
  // campus HECG / HECG_AIX) et FORM-<classe> = adresses @hecg.fr UNIQUEMENT, portées par une fiche « 📧 Liste ».
  // Les fiches personnes gardent leur adresse perso (classe, statut, MA-… → perso) et ne portent aucun de ces libellés.
  // (ancien commentaire) Les libellés de diffusion HECG_<classe>,
  // HECG_Formateurs, FORM-<classe> ne sont PAS posés sur les fiches personnes : Gmail enverrait aussi aux
  // mails perso (il prend toutes les adresses d'une fiche). Chaque libellé de diffusion est porté par UNE
  // fiche « 📧 Liste <libellé> » qui ne contient que les adresses @hecg.fr (demande direction 2026-11-27).
  var parId = {};
  personnes.forEach(function (c) { (c._ids || []).forEach(function (k) { parId[k] = c; }); });
  var diff = sc2ExtractGroupesDiffusion_(ss).concat(sc2ExtractGroupesFormateursParClasse_(ss)), sansFiche = 0, listes = {}, mailHecgEtu = {}, horsDomaine = [];
  var parMail = {}, nomDe = {}, pnDe = {}, horsDomLib = {};   // adresse (perso ou @hecg.fr) → personne / nom : ajustements manuels et vue « Libellés »
  personnes.forEach(function (c) { (c.emails || (c.email ? [c.email] : [])).forEach(function (e) { e = String(e || '').trim().toLowerCase(); if (e && !parMail[e]) parMail[e] = c; }); });
  function ajouterListe_(L, e, qui) {
    var k = String(e || '').trim().toLowerCase();
    if (!k) return;
    if (!nomDe[k]) { nomDe[k] = ((qui.prenom || '') + ' ' + (qui.nom || '')).trim(); pnDe[k] = { prenom: String(qui.prenom || '').trim(), nom: String(qui.nom || '').trim() }; }
    if (!/@hecg\.fr$/.test(k)) { var hd = horsDomLib[k] = horsDomLib[k] || { adresse: k, nom: ((qui.prenom || '') + ' ' + (qui.nom || '')).trim(), libelles: [] }; if (L.nom && hd.libelles.indexOf(L.nom) === -1) hd.libelles.push(L.nom); if (horsDomaine.indexOf(k) === -1) { horsDomaine.push(k); Logger.log('⚠️ Adresse non @hecg.fr écartée des listes : ' + k + ' (' + ((qui.prenom || '') + ' ' + (qui.nom || '')).trim() + ' — colonne « Mail HECG » à corriger)'); } return; }
    if (!L._vus[k]) { L._vus[k] = 1; L.emails.push(k); }
  }
  diff.forEach(function (d) {
    var k = d.diffusionKey, id;
    if (k.indexOf('ETU_') === 0) id = 'etu:' + k.slice(4);
    else if (k.indexOf('FORM_') === 0) id = 'perso:' + k.slice(5);
    else { var cl = String(d.labels[0]).replace(/^FORM-/, ''), r = k.slice('FORMCLASSE_'.length); id = 'perso:' + r.slice(0, r.length - cl.length - 1); }
    if (k.indexOf('ETU_') === 0 && d.emails[0]) mailHecgEtu[id] = d.emails[0];
    // (2026-11-30) l'adresse @hecg.fr n'est plus ajoutée à la fiche de la personne : les fiches « Liste » ne portent
    // plus que l'adresse du groupe, il n'y a donc plus de rattachement au profil d'annuaire à éviter.
    if (!parId[id]) sansFiche++;
    else d.emails.forEach(function (e) { e = String(e || '').trim().toLowerCase(); if (e && !parMail[e]) parMail[e] = parId[id]; });
    d.labels.forEach(function (l) {
      if (!l) return;
      var L = listes[l] = listes[l] || { prenom: '📧 Liste', nom: l, emails: [], labels: [l], diffusionKey: 'LISTE_' + l, _vus: {} };
      d.emails.forEach(function (e) { ajouterListe_(L, e, d); });
    });
  });
  // Libellés de campus (« HECG » = Marseille, « HECG_AIX ») : retirés des fiches personnes → fiche liste @hecg.fr du campus
  personnes.forEach(function (c) {
    var labs = c.labels || [c.label];
    var campus = labs.filter(function (l) { return /^HECG(_|$)/.test(String(l || '')); });
    if (!campus.length) return;
    c.labels = labs.filter(function (l) { return campus.indexOf(l) === -1; }); delete c.label;
    var mh = (c._ids || []).map(function (k2) { return mailHecgEtu[k2]; }).filter(Boolean)[0];
    campus.forEach(function (l) {
      var L = listes[l] = listes[l] || { prenom: '📧 Liste', nom: l, emails: [], labels: [l], diffusionKey: 'LISTE_' + l, _vus: {} };
      if (mh) ajouterListe_(L, mh, c);
    });
  });
  if (sansFiche) Logger.log('⚠️ ' + sansFiche + ' entrée(s) de diffusion sans personne CRM correspondante.');
  // Une fiche Google accepte au plus 100 adresses : au-delà de 90, la liste est répartie sur plusieurs fiches au même libellé.
  // Décision direction 2026-12-01 (annule celle du 2026-11-30) : les libellés Contacts restent ceux du CRM et
  // contiennent les ADRESSES (ex. HECG_DCG3A = adresses @hecg.fr des étudiants de DCG3A) — plus jamais l'adresse
  // d'un groupe Google Workspace. Les groupes Workspace existent à côté, pour la clarté du domaine seulement.
  // Ajustements manuels (Pilotage Workspace › Libellés, feuille LIBELLES_AJUSTEMENTS) appliqués ici.
  var ajust = sc2Ajustements_(ss);
  ajust.forEach(function (a) {
    if (!sc2EstLibDiffusion_(a.libelle)) return;
    var L = listes[a.libelle] = listes[a.libelle] || { prenom: '📧 Liste', nom: a.libelle, emails: [], labels: [a.libelle], diffusionKey: 'LISTE_' + a.libelle, _vus: {} };
    if (a.action === 'retirer') {
      if (L._vus[a.adresse]) { delete L._vus[a.adresse]; L.emails = L.emails.filter(function (e) { return e !== a.adresse; }); a.effet = 'retirée de la liste'; } else a.effet = 'absente de la liste (rien à retirer)';
    } else if (!/@hecg\.fr$/.test(a.adresse)) a.effet = 'refusée : ce libellé ne contient que des adresses @hecg.fr';
    else if (L._vus[a.adresse]) a.effet = 'déjà présente automatiquement';
    else { L._vus[a.adresse] = 1; L.emails.push(a.adresse); (L._manuel = L._manuel || {})[a.adresse] = 1; a.effet = 'ajoutée'; }
    if (!nomDe[a.adresse] && parMail[a.adresse]) nomDe[a.adresse] = sc2NomAff_(parMail[a.adresse]);
  });
  var fichesListes = [], vueDiff = [], parAdr = {};
  Object.keys(listes).sort().forEach(function (k) {
    if (SC2_LISTES_MASQUEES.indexOf(k) !== -1) return;   // listes supprimées à la demande de la direction (ni fiche, ni groupe)
    var L = listes[k]; delete L._vus; L.emails.sort();
    if (opts.vue) vueDiff.push({ libelle: k, membres: L.emails.map(function (e) { return { email: e, nom: nomDe[e] || '', manuel: !!(L._manuel || {})[e] }; }) });
    delete L._manuel;
    if (opts.adresses) { fichesListes.push(L); return; }
    // Décision direction 2026-12-01 : PLUS AUCUNE fiche « 📧 Liste ». Comme avant : une fiche par adresse @hecg.fr,
    // au nom de la personne, ne contenant que cette adresse et portant ses libellés HECG_… / FORM-… / HECG / HECG_AIX.
    L.emails.forEach(function (e) {
      var F = parAdr[e];
      if (!F) {
        var pn = pnDe[e] || (parMail[e] ? { prenom: parMail[e].prenom || '', nom: parMail[e].nom || '' } : { prenom: '', nom: e.split('@')[0] });
        F = parAdr[e] = { prenom: pn.prenom, nom: pn.nom, emails: [e], labels: [], diffusionKey: 'ADR_' + e };
        fichesListes.push(F);
      }
      if (F.labels.indexOf(k) === -1) F.labels.push(k);
    });
  });

  // Règle direction 2026-11-30 : les libellés « perso » (classe, statut, campus, Formateurs, Encadrants, MA-…) ne
  // renvoient QUE des adresses personnelles → aucune adresse @hecg.fr sur une fiche personne (les adresses @hecg.fr
  // ne vivent que dans les groupes Workspace / fiches « 📧 Liste »). Fiches restées sans adresse : listées.
  var sansMailPerso = [];
  personnes.forEach(function (c) {
    var avant = (c.emails || (c.email ? [c.email] : [])).filter(Boolean), apres = avant.filter(function (e) { return e && !/@hecg\.fr$/i.test(String(e).trim()); });
    if (apres.length !== avant.length) { c.emails = apres; if (c.email && /@hecg\.fr$/i.test(c.email)) delete c.email; if (!apres.length) sansMailPerso.push(sc2NomAff_(c) + ' — ' + sc2Cat_(c)); }
  });
  // Ajustements manuels des libellés perso : la personne est retrouvée par l'une de ses adresses (perso ou @hecg.fr)
  ajust.forEach(function (a) {
    if (sc2EstLibDiffusion_(a.libelle)) return;
    var c = parMail[a.adresse];
    if (!c) { a.effet = 'introuvable : aucune personne du CRM ne porte cette adresse'; return; }
    var labs = (c.labels || (c.label ? [c.label] : [])).filter(Boolean); delete c.label; c.labels = labs;
    if (a.action === 'retirer') {
      if (labs.indexOf(a.libelle) !== -1) { c.labels = labs.filter(function (l) { return l !== a.libelle; }); a.effet = sc2NomAff_(c) + ' retiré(e) du libellé'; } else a.effet = sc2NomAff_(c) + ' n’avait pas ce libellé';
    } else if (labs.indexOf(a.libelle) !== -1) a.effet = sc2NomAff_(c) + ' l’avait déjà automatiquement';
    else { labs.push(a.libelle); (c._manuel = c._manuel || {})[a.libelle] = 1; a.effet = sc2NomAff_(c) + ' ajouté(e)' + ((c.emails || []).filter(Boolean).length ? '' : ' — ⚠️ aucune adresse perso connue'); }
  });
  var vue = null;
  if (opts.vue) {
    var perso = {}, annuaire = {}, adr1 = new Map();
    Object.keys(parMail).forEach(function (e) { if (!adr1.has(parMail[e])) adr1.set(parMail[e], e); });
    personnes.forEach(function (c) {
      var mails = (c.emails || []).filter(Boolean).map(function (e) { return String(e).trim().toLowerCase(); });
      (c.labels || (c.label ? [c.label] : [])).forEach(function (l) {
        if (!l || sc2EstLibDiffusion_(l)) return;
        (perso[l] = perso[l] || []).push({ nom: sc2NomAff_(c), cat: sc2Cat_(c), emails: mails, manuel: !!(c._manuel || {})[l], cle: mails[0] || adr1.get(c) || '' });
      });
    });
    Object.keys(parMail).forEach(function (e) { annuaire[e] = sc2NomAff_(parMail[e]); });
    Object.keys(nomDe).forEach(function (e) { if (!annuaire[e] && nomDe[e]) annuaire[e] = nomDe[e]; });
    vue = { effectifs: sc2EffectifsClasses_(ss), horsDomaine: Object.keys(horsDomLib).map(function (k) { return horsDomLib[k]; }),
      diffusion: vueDiff, perso: Object.keys(perso).sort().map(function (l) { return { libelle: l, membres: perso[l].sort(function (a, b) { return a.nom.localeCompare(b.nom, 'fr'); }) }; }),
      ajustements: ajust, annuaire: annuaire, masquees: SC2_LISTES_MASQUEES };
  }
  personnes.forEach(function (c) { delete c._manuel; });

  // Un numéro = une seule personne (la prioritaire) ; les autres perdent ce numéro sur leur fiche.
  personnes.sort(function (a, b) { return sc2Priorite_(a) - sc2Priorite_(b); });
  var proprio = {}, conflits = [];
  personnes.forEach(function (c) {
    var k = sc2Tel1_(c); if (!k) return;
    if (proprio[k]) { conflits.push({ tel: sc2TelVal_(c), garde: sc2NomAff_(proprio[k]) + ' — ' + sc2Cat_(proprio[k]), retire: sc2NomAff_(c) + ' — ' + sc2Cat_(c) }); c.phones = []; c._telRetire = true; }
    else proprio[k] = c;
  });
  sc2IndexerTelephones_(personnes);
  return { personnes: personnes, fusions: fusions, conflits: conflits, proprio: proprio, listes: fichesListes, horsDomaine: horsDomaine, sansMailPerso: sansMailPerso, vue: vue };
}

// Données propres à la fiche (source CONTACT) — hors profil Google / annuaire Workspace que l'API fusionne à la lecture
function sc2DuContact_(arr) { return (arr || []).filter(function (x) { var src = x && x.metadata && x.metadata.source; return !src || src.type === 'CONTACT'; }); }
function sc2PhonesContact_(f) { return sc2DuContact_(f.phoneNumbers); }

// Plan pour UN compte Google (existants = sc2LireContactsExistants_).
function sc2PlanUnicite_(existants, crm) {
  var personnes = crm.personnes, proprio = crm.proprio;
  var fiches = existants.filter(function (e) { return !sc2EstContactDiffusion_(e); });
  var nbDiffusion = existants.length - fiches.length;
  var idxNk = {}, idxMail = {}, idxTel = {};
  fiches.forEach(function (f) {
    var n = (f.names || [])[0] || {}, k = sc2NameKey_(n.familyName, n.givenName);
    if (k) (idxNk[k] = idxNk[k] || []).push(f);
    (f.emailAddresses || []).forEach(function (e) { var m = String(e.value || '').trim().toLowerCase(); if (m) (idxMail[m] = idxMail[m] || []).push(f); });
    sc2PhonesContact_(f).forEach(function (p) { var t = sc2CleTel_(p.value); if (t) (idxTel[t] = idxTel[t] || []).push(f); });
  });
  function telsDe(f) { return sc2PhonesContact_(f).map(function (p) { return sc2CleTel_(p.value); }).filter(Boolean); }

  // Paires (personne, fiche) candidates avec score ; nkDe[rn] = personnes dont la fiche porte exactement le nom + prénom
  var paires = [], nkDe = {};
  personnes.forEach(function (c, pi) {
    var sc = new Map(), tel = sc2Tel1_(c), fam = sc2NomF_(c.nom);
    function plus(f, s) { sc.set(f, (sc.get(f) || 0) + s); }
    (idxNk[sc2NameKey_(c.nom, c.prenom)] || []).forEach(function (f) { plus(f, 4); (nkDe[f.resourceName] = nkDe[f.resourceName] || []).push(pi); });
    sc2Mails_(c).forEach(function (m) { (idxMail[m] || []).forEach(function (f) { plus(f, 2); }); });
    if (tel) (idxTel[tel] || []).forEach(function (f) { if (sc2NomF_(((f.names || [])[0] || {}).familyName) === fam) plus(f, 3); });
    sc.forEach(function (s, f) {
      var t = telsDe(f), bonus = (tel && t.length === 1 && t[0] === tel ? 3 : 0) + (tel && t.indexOf(tel) >= 0 ? 1 : 0)
        + (c.entreprise && sc2NomF_(((f.organizations || [])[0] || {}).name) === sc2NomF_(c.entreprise) ? 1 : 0)
        + Math.min((f.memberships || []).length, 5) * 0.1 - t.length * 0.05;
      paires.push({ pi: pi, f: f, s: s, b: bonus });
    });
  });
  paires.sort(function (a, b) { return b.s - a.s || b.b - a.b; });
  var aff = new Map(), prise = {};
  paires.forEach(function (p) { if (aff.has(p.pi) || prise[p.f.resourceName]) return; aff.set(p.pi, p.f); prise[p.f.resourceName] = p.pi; });

  // Fiches de diffusion : on garde UNE fiche par clé attendue (ADR_<adresse @hecg.fr>, 2026-12-01) ; les anciennes fiches
  // de diffusion individuelles (ETU_/FORM_/FORMCLASSE_), les listes obsolètes et les doublons de liste sont supprimés.
  var listesOk = {}, listesVues = {};
  (crm.listes || []).forEach(function (L) { listesOk[L.diffusionKey] = 1; });
  var diffusionSuppr = existants.filter(sc2EstContactDiffusion_).filter(function (e) {
    var k = ((e.userDefined || []).filter(function (u) { return u.key === 'HECG_DIFFUSION_ID'; })[0] || {}).value || '';
    if (!listesOk[k] || listesVues[k]) return true;
    listesVues[k] = 1; return false;
  }).map(function (e) { return e.resourceName; });
  var plan = { diffusionSuppr: diffusionSuppr, fiches: fiches.length, diffusion: nbDiffusion, personnes: personnes.length, aff: aff,
    doublons: [], telFix: [], orphelins: [], sansFiche: [], horsCrmMultiTel: 0 };

  // Doublons : fiche non retenue portant exactement le nom + prénom d'une personne qui a déjà sa fiche.
  fiches.forEach(function (f) {
    if (prise[f.resourceName] !== undefined) return;
    var pis = (nkDe[f.resourceName] || []).filter(function (pi) { return aff.has(pi); });
    if (!pis.length) return;
    var c = personnes[pis[0]], g = aff.get(pis[0]);
    plan.doublons.push({ rn: f.resourceName, nom: sc2NomAff_(c), cat: sc2Cat_(c),
      tels: sc2PhonesContact_(f).map(function (p) { return p.value; }), garde: g.resourceName,
      telsGarde: sc2PhonesContact_(g).map(function (p) { return p.value; }) });
    prise[f.resourceName] = -1;
  });

  // Fiche retenue : un seul numéro, celui du CRM (à défaut un n° Google qui n'appartient à personne d'autre).
  var utilises = {};
  Object.keys(proprio).forEach(function (k) { utilises[k] = 1; });
  aff.forEach(function (f, pi) {
    var c = personnes[pi], tel = sc2Tel1_(c), avant = sc2PhonesContact_(f).map(function (p) { return p.value; });
    var cible = '';
    if (tel) cible = sc2TelVal_(c);
    else {
      var libre = avant.filter(function (v) { var k = sc2CleTel_(v); return k && !utilises[k] && !sc2NumeroAutrui_(c, v); })[0];
      if (libre) { cible = sc2FormatPhone_(libre) || libre; utilises[sc2CleTel_(libre)] = 1; }
    }
    var ok = cible ? (avant.length === 1 && sc2CleTel_(avant[0]) === sc2CleTel_(cible)) : !avant.length;
    if (!ok) plan.telFix.push({ rn: f.resourceName, etag: f.etag, nom: sc2NomAff_(c), cat: sc2Cat_(c), avant: avant, apres: cible,
      motif: avant.length > 1 ? 'plusieurs numéros' : !avant.length ? 'numéro manquant' : !cible ? 'numéro d\'une autre personne' : 'numéro différent du CRM' });
  });

  // Fiches sans lien avec le CRM portant le numéro d'une personne du CRM → on retire ce numéro.
  fiches.forEach(function (f) {
    if (prise[f.resourceName] !== undefined) return;
    var ph = sc2PhonesContact_(f);
    if (ph.length > 1) plan.horsCrmMultiTel++;
    var retirer = ph.filter(function (p) { return proprio[sc2CleTel_(p.value)]; });
    if (!retirer.length) return;
    var n = (f.names || [])[0] || {};
    plan.orphelins.push({ rn: f.resourceName, etag: f.etag, nom: ((n.givenName || '') + ' ' + (n.familyName || '')).trim() || '(sans nom)',
      retirer: retirer.map(function (p) { return p.value + ' → ' + sc2NomAff_(proprio[sc2CleTel_(p.value)]); }),
      garder: ph.filter(function (p) { return !proprio[sc2CleTel_(p.value)]; }).map(function (p) { return p.value; }) });
  });

  personnes.forEach(function (c, pi) { if (!aff.has(pi)) plan.sansFiche.push(sc2NomAff_(c) + ' — ' + sc2Cat_(c)); });
  return plan;
}

// Applique le plan. opts.supprimer=false → n'efface aucun doublon. Retourne un bilan.
function sc2AppliquerUnicite_(token, plan, opts) {
  opts = opts || {};
  var bilan = { supprimes: 0, diffusionSupprimees: 0, telCorriges: 0, telRetires: 0, erreurs: [] };
  var rd = plan.diffusionSuppr || [];   // anciennes fiches de diffusion : leur contenu est désormais sur la fiche unique
  for (var q = 0; q < rd.length; q += 400) {
    var rr = sc2ApiCall_('https://people.googleapis.com/v1/people:batchDeleteContacts', { method: 'post', contentType: 'application/json',
      headers: sc2AuthHeader_(token), payload: JSON.stringify({ resourceNames: rd.slice(q, q + 400) }) });
    if (rr.error || rr._parseError) bilan.erreurs.push('Suppression fiches de diffusion : ' + (rr.error ? rr.error.message : 'réponse non-JSON'));
    else bilan.diffusionSupprimees += Math.min(400, rd.length - q);
  }
  if (opts.supprimer !== false && plan.doublons.length) {
    var rns = plan.doublons.map(function (d) { return d.rn; });
    for (var i = 0; i < rns.length; i += 400) {
      var r = sc2ApiCall_('https://people.googleapis.com/v1/people:batchDeleteContacts', { method: 'post', contentType: 'application/json',
        headers: sc2AuthHeader_(token), payload: JSON.stringify({ resourceNames: rns.slice(i, i + 400) }) });
      if (r.error || r._parseError) bilan.erreurs.push('Suppression doublons : ' + (r.error ? r.error.message : 'réponse non-JSON'));
      else bilan.supprimes += Math.min(400, rns.length - i);
    }
  }
  var maj = plan.telFix.map(function (t) { return { rn: t.rn, etag: t.etag, phones: t.apres ? [t.apres] : [], fix: 1 }; })
    .concat(plan.orphelins.map(function (o) { return { rn: o.rn, etag: o.etag, phones: o.garder, fix: 0 }; }));
  for (var j = 0; j < maj.length; j += 150) {
    var lot = maj.slice(j, j + 150), etags = null;
    for (var essai = 0; essai < 2; essai++) {
      var contacts = {};
      lot.forEach(function (u) { contacts[u.rn] = { etag: (etags && etags[u.rn]) || u.etag, phoneNumbers: u.phones.map(function (v, k) { return { value: v, type: k ? 'other' : 'mobile' }; }) }; });
      var res = sc2ApiCall_('https://people.googleapis.com/v1/people:batchUpdateContacts', { method: 'post', contentType: 'application/json',
        headers: sc2AuthHeader_(token), payload: JSON.stringify({ contacts: contacts, updateMask: 'phoneNumbers', readMask: 'names' }) });
      if (!res.error && !res._parseError) {
        lot.forEach(function (u) { if (u.fix) bilan.telCorriges++; else bilan.telRetires++; });
        break;
      }
      if (essai === 0 && res.error && /etag|FAILED_PRECONDITION/i.test(String(res.error.message || '') + res.error.status)) { etags = sc2RafraichirEtags_(token, lot.map(function (u) { return u.rn; })); continue; }
      bilan.erreurs.push('Numéros (lot ' + (Math.floor(j / 150) + 1) + ') : ' + (res.error ? res.error.message : 'réponse non-JSON'));
      break;
    }
  }
  SC2_DERNIER_BILAN = bilan;
  return bilan;
}

// Résumé compact d'un plan (page Pilotage Workspace / journal)
function sc2ResumePlan_(compte, plan, max) {
  max = max || 400;
  return { compte: compte, fiches: plan.fiches, diffusion: plan.diffusion, personnes: plan.personnes,
    nbDiffusionSuppr: (plan.diffusionSuppr || []).length, nbDoublons: plan.doublons.length, nbTelFix: plan.telFix.length, nbOrphelins: plan.orphelins.length, nbSansFiche: plan.sansFiche.length,
    horsCrmMultiTel: plan.horsCrmMultiTel,
    motifs: plan.telFix.reduce(function (a, t) { a[t.motif] = (a[t.motif] || 0) + 1; return a; }, {}),
    doublons: plan.doublons.slice(0, max).map(function (d) { return { nom: d.nom, cat: d.cat, tels: d.tels, telsGarde: d.telsGarde }; }),
    telFix: plan.telFix.slice(0, max).map(function (t) { return { nom: t.nom, cat: t.cat, avant: t.avant, apres: t.apres, motif: t.motif }; }),
    orphelins: plan.orphelins.slice(0, max).map(function (o) { return { nom: o.nom, retirer: o.retirer, garder: o.garder }; }),
    sansFiche: plan.sansFiche.slice(0, 60) };
}

// ── Page Pilotage Workspace : audit / correction d'un compte ──
function _pilContactsAudit_(ss, compte, appliquer) {
  var comptes = compte ? [compte] : SC2_TARGET_USERS.slice();
  comptes.forEach(function (c) { if (SC2_TARGET_USERS.indexOf(c) === -1) throw new Error('Compte non synchronisé : ' + c); });
  var crm = sc2PersonnesCrm_(ss), out = [];
  comptes.forEach(function (c) {
    try {
      var token = sc2GetToken_(c), bilan = null;
      if (appliquer) {
        SC2_DERNIER_BILAN = null;
        sc2SyncCompteComplet_(c, crm, Date.now() + 270000);
        bilan = SC2_DERNIER_BILAN || { supprimes: 0, diffusionSupprimees: 0, telCorriges: 0, telRetires: 0, erreurs: [] };
      }
      var existants = sc2LireContactsExistants_(token), plan = sc2PlanUnicite_(existants, crm);
      var r = sc2ResumePlan_(c, plan, compte ? 400 : 40);
      if (bilan) r.bilan = bilan;
      out.push(r);
    } catch (e) { out.push({ compte: c, erreur: String(e.message || e) }); }
  });
  return { comptes: out, fusions: crm.fusions.slice(0, 300), nbFusions: crm.fusions.length, conflits: crm.conflits.slice(0, 300), nbConflits: crm.conflits.length,
    nbPersonnes: crm.personnes.length, sansTel: crm.personnes.filter(function (p) { return !sc2Tel1_(p); }).length };
}

// Éditeur : vérification à blanc de tous les comptes (journal d'exécution)
function verifierUniciteContacts_() {
  var R = _pilContactsAudit_(SpreadsheetApp.getActiveSpreadsheet(), '', false);
  Logger.log('CRM : ' + R.nbPersonnes + ' personnes (' + R.nbFusions + ' fusion(s) de lignes en double, ' + R.nbConflits + ' numéro(s) partagé(s), ' + R.sansTel + ' sans numéro).');
  R.comptes.forEach(function (c) {
    if (c.erreur) { Logger.log(c.compte + ' : ERREUR ' + c.erreur); return; }
    Logger.log(c.compte + ' : ' + c.fiches + ' fiches (+' + c.diffusion + ' diffusion) | doublons ' + c.nbDoublons + ' | numéros à corriger ' + c.nbTelFix
      + ' | n° CRM sur fiches hors CRM ' + c.nbOrphelins + ' | personnes sans fiche ' + c.nbSansFiche + ' | détail numéros : ' + JSON.stringify(c.motifs));
  });
  return R;
}

// Éditeur : inspecte toutes les fiches d'un compte dont le nom contient `motif` (diagnostic).
function inspecterContactLambot_() { return inspecterContact_('lambot', 'm.mokhtari@hecg.fr'); }
function inspecterContact_(motif, compte) {
  var token = sc2GetToken_(compte), m = sc2NomF_(motif);
  var url = 'https://people.googleapis.com/v1/people/me/connections?pageSize=1000&personFields=names,phoneNumbers,emailAddresses,organizations,memberships,userDefined,metadata', page = null, n = 0, grp = {};
  sc2ApiCall_('https://people.googleapis.com/v1/contactGroups?pageSize=1000', { headers: sc2AuthHeader_(token) }).contactGroups.forEach(function (g) { grp[g.resourceName] = g.name; });
  do {
    var d = sc2ApiCall_(url + (page ? '&pageToken=' + encodeURIComponent(page) : ''), { headers: sc2AuthHeader_(token) });
    (d.connections || []).forEach(function (c) {
      var nm = (c.names || []).map(function (x) { return x.displayName; }).join(' / ');
      if (sc2NomF_(nm).indexOf(m) === -1) return; n++;
      Logger.log(c.resourceName + ' | ' + nm + ' | tél : ' + (c.phoneNumbers || []).map(function (p) { return p.value + ' (' + (p.type || '') + ')'; }).join(', ')
        + ' | mails : ' + (c.emailAddresses || []).map(function (e) { return e.value; }).join(', ') + ' | org : ' + (c.organizations || []).map(function (o) { return o.name; }).join(', ')
        + ' | libellés : ' + (c.memberships || []).map(function (x) { var r = x.contactGroupMembership && x.contactGroupMembership.contactGroupResourceName; return grp[r] || r; }).join(', ')
        + ' | perso : ' + JSON.stringify(c.userDefined || []) + ' | sources : ' + JSON.stringify(((c.metadata || {}).sources || []).map(function (s) { return s.type + ':' + (s.updateTime || ''); })));
    });
    page = d.nextPageToken;
  } while (page);
  var crm = sc2PersonnesCrm_(SpreadsheetApp.getActiveSpreadsheet());
  crm.personnes.filter(function (p) { return sc2NomF_(p.nom + ' ' + p.prenom).indexOf(m) >= 0; }).forEach(function (p) {
    Logger.log('CRM : ' + JSON.stringify({ nom: p.nom, prenom: p.prenom, cat: p._cat, tel: p.phones, mails: p.emails, labels: p.labels, ent: p.entreprise, fusion: p._fusion }));
  });
  Logger.log(n + ' fiche(s) Google trouvée(s).');
}

// ── Synchro complète d'UN compte (sauvegarde → unicité → réécriture des fiches) ──
function sc2SyncCompteComplet_(email, crm, deadline) {
  var valides = crm.personnes.filter(function (c) { return sc2Tel1_(c) || c.entreprise || c.nom || c.prenom; });
  var libelles = new Set();
  valides.concat(crm.listes || []).forEach(function (c) { (c.labels || [c.label]).forEach(function (l) { if (l) libelles.add(l); }); });
  sc2SyncUser_(email, valides, libelles, deadline, crm.listes || [], crm);
}

// ═════════════ SAUVEGARDES & RESTAURATION (« bouton de repentir ») ═════════════
// Avant toute modification d'un compte : copie intégrale de TOUTES ses fiches (tous les champs
// modifiables + libellés) dans un fichier JSON sur Drive (dossier « CRM HECG — Sauvegardes contacts »).
// La toute première sauvegarde de chaque compte (« ORIGINE ») n'est jamais purgée ; les 12 dernières
// sont conservées. Restaurer = remettre chaque fiche exactement dans l'état sauvegardé, recréer les fiches
// supprimées, retirer les fiches créées depuis par la synchro ; puis la synchro de ce compte est
// suspendue jusqu'à réactivation (sinon elle referait les mêmes changements la nuit suivante).
var SC2_SAUV_DOSSIER = 'CRM HECG — Sauvegardes contacts', SC2_SAUV_H = ['Date', 'Compte', 'Fichier (ID)', 'Fiches', 'Origine', 'Type', 'Restaurée le', 'Par'];
// Dossier rangé le 2026-11-28 dans « 04 - CRM HECG » (dossier des sauvegardes du CRM) : on le vise par son ID.
var SC2_SAUV_DOSSIER_ID = '1ob5qo0ItJ0Q_XBSbn0JjOdS5ZCEPD2ue', SC2_CRM_DOSSIER_ID = '1xTUfVgbMVT_puAyvUvO77HrGkIKwuKuC';
function sc2SauvDossier_() {
  try { var f = DriveApp.getFolderById(SC2_SAUV_DOSSIER_ID); if (!f.isTrashed()) return f; } catch (e) {}
  var it = DriveApp.getFoldersByName(SC2_SAUV_DOSSIER);
  if (it.hasNext()) return it.next();
  try { return DriveApp.getFolderById(SC2_CRM_DOSSIER_ID).createFolder(SC2_SAUV_DOSSIER); } catch (e2) { return DriveApp.createFolder(SC2_SAUV_DOSSIER); }
}
function sc2SauvFeuille_() { return _pilFeuille_(SpreadsheetApp.getActiveSpreadsheet(), 'CONTACTS_SAUVEGARDES', SC2_SAUV_H); }
function sc2Groupes_(token) {
  var m = {}, page = null;
  do {
    var d = sc2ApiCall_('https://people.googleapis.com/v1/contactGroups?pageSize=1000' + (page ? '&pageToken=' + encodeURIComponent(page) : ''), { headers: sc2AuthHeader_(token) });
    if (d.error || d._parseError) throw new Error('Lecture des libellés impossible : ' + (d.error ? d.error.message : 'réponse non-JSON'));
    (d.contactGroups || []).forEach(function (g) { m[g.resourceName] = g.name; });
    page = d.nextPageToken;
  } while (page);
  return m;
}
function sc2SauvegarderCompte_(compte, token, existants, origine) {
  if (!existants || !existants.length) throw new Error('aucune fiche lue — sauvegarde refusée par prudence');
  var ws = sc2SauvFeuille_(), lignes = ws.getLastRow() > 1 ? ws.getRange(2, 1, ws.getLastRow() - 1, SC2_SAUV_H.length).getValues() : [];
  var dejaOrigine = lignes.some(function (r) { return r[1] === compte && r[5] === 'ORIGINE'; });
  var d = new Date(), tag = Utilities.formatDate(d, 'Europe/Paris', 'yyyyMMdd-HHmmss');
  var f = sc2SauvDossier_().createFile('contacts_' + compte + '_' + tag + '.json',
    JSON.stringify({ type: 'contacts', compte: compte, date: d.toISOString(), origine: origine, groupes: sc2Groupes_(token), contacts: existants }), 'application/json');
  ws.appendRow([d, compte, f.getId(), existants.length, origine, dejaOrigine ? 'sauvegarde' : 'ORIGINE', '', '']);
  // Purge : garder ORIGINE + les 12 plus récentes du compte
  var miennes = [];
  lignes.forEach(function (r, i) { if (r[1] === compte && r[5] === 'sauvegarde') miennes.push({ i: i + 2, id: r[2], t: new Date(r[0]).getTime() }); });
  miennes.sort(function (a, b) { return b.t - a.t; });
  miennes.slice(11).sort(function (a, b) { return b.i - a.i; }).forEach(function (x) {
    try { DriveApp.getFileById(x.id).setTrashed(true); } catch (e) {}
    ws.deleteRow(x.i);
  });
  return f.getId();
}
function sc2ListeSauvegardes_() {
  var ws = sc2SauvFeuille_();
  if (ws.getLastRow() < 2) return [];
  return ws.getRange(2, 1, ws.getLastRow() - 1, SC2_SAUV_H.length).getValues().map(function (r) {
    return { date: r[0] instanceof Date ? r[0].toISOString() : String(r[0]), compte: r[1], id: r[2], fiches: r[3], origine: r[4], type: r[5],
      restauree: r[6] instanceof Date ? r[6].toISOString() : String(r[6] || ''), par: r[7] };
  }).reverse();
}
function sc2SyncSuspendue_(compte) { return !!PropertiesService.getScriptProperties().getProperty('SC2_PAUSE_' + compte); }
function sc2Reprendre_(compte) { PropertiesService.getScriptProperties().deleteProperty('SC2_PAUSE_' + compte); }
function sc2Suspensions_() {
  return SC2_TARGET_USERS.filter(sc2SyncSuspendue_).map(function (c) { return { compte: c, depuis: PropertiesService.getScriptProperties().getProperty('SC2_PAUSE_' + c) }; });
}

var SC2_LECTURE_SEULE = ['metadata', 'displayName', 'displayNameLastFirst', 'canonicalForm', 'formattedType', 'formattedProtocol'];
function sc2Nettoyer_(v) {   // retire les champs en lecture seule
  if (Array.isArray(v)) return v.map(sc2Nettoyer_);
  if (v && typeof v === 'object') {
    var o = {};
    Object.keys(v).forEach(function (k) { if (SC2_LECTURE_SEULE.indexOf(k) === -1) o[k] = sc2Nettoyer_(v[k]); });
    return o;
  }
  return v;
}
var SC2_GROUPES_SYSTEME = ['myContacts', 'starred', 'all', 'chatBuddies', 'friends', 'family', 'coworkers', 'blocked'];
function sc2PersonneRestauree_(c, nomDuGroupe, rnParNom) {
  var p = {};
  SC2_CHAMPS_RESTAURES.forEach(function (f) {
    if (f === 'memberships') return;
    p[f] = sc2Nettoyer_(f === 'names' ? (sc2DuContact_(c[f]).length ? sc2DuContact_(c[f]) : (c[f] || []).slice(0, 1)) : sc2DuContact_(c[f]));
  });
  p.memberships = (c.memberships || []).map(function (m) {
    var rn = m.contactGroupMembership && m.contactGroupMembership.contactGroupResourceName;
    if (!rn) return null;
    if (rn === 'contactGroups/myContacts' || rn === 'contactGroups/starred') return { contactGroupMembership: { contactGroupResourceName: rn } };
    var nr = rnParNom[nomDuGroupe[rn]];
    return nr ? { contactGroupMembership: { contactGroupResourceName: nr } } : null;
  }).filter(Boolean);
  return p;
}

// Restaure un fichier de sauvegarde (contacts d'un compte, ou annuaire Workspace).
function sc2RestaurerSauvegarde_(fileId, par) {
  var S = JSON.parse(DriveApp.getFileById(fileId).getBlob().getDataAsString());
  var bilan = { restaurees: 0, recreees: 0, retirees: 0, erreurs: [] };
  if (S.type === 'annuaire') {
    S.entrees.forEach(function (x) {
      try { _wsFetch_('put', '/users/' + encodeURIComponent(x.email), { phones: x.phones || [] }); bilan.restaurees++; }
      catch (e) { bilan.erreurs.push(x.email + ' : ' + String(e.message || e).slice(0, 120)); }
    });
  } else {
    var compte = S.compte, token = sc2GetToken_(compte);
    PropertiesService.getScriptProperties().setProperty('SC2_PAUSE_' + compte, new Date().toISOString());   // la synchro de nuit ne refait pas les changements
    var nomDuGroupe = S.groupes || {}, actuels = sc2Groupes_(token), rnParNom = {};
    Object.keys(actuels).forEach(function (rn) { rnParNom[actuels[rn]] = rn; });
    Object.keys(nomDuGroupe).forEach(function (rn) {   // libellés supprimés depuis → recréés
      var nom = nomDuGroupe[rn];
      if (rnParNom[nom] || SC2_GROUPES_SYSTEME.indexOf(String(rn).split('/')[1]) >= 0) return;
      var cg = sc2ApiCall_('https://people.googleapis.com/v1/contactGroups', { method: 'post', contentType: 'application/json', headers: sc2AuthHeader_(token),
        payload: JSON.stringify({ contactGroup: { name: nom } }) });
      if (cg.resourceName) rnParNom[nom] = cg.resourceName;
      Utilities.sleep(400);
    });
    var maintenant = sc2LireContactsExistants_(token), parRn = {};
    maintenant.forEach(function (c) { parRn[c.resourceName] = c; });
    var sauves = {};
    S.contacts.forEach(function (c) { sauves[c.resourceName] = 1; });
    var aMaj = [], aCreer = [];
    S.contacts.forEach(function (c) { if (parRn[c.resourceName]) aMaj.push(c); else aCreer.push(c); });
    for (var i = 0; i < aMaj.length; i += 150) {
      var lot = {};
      aMaj.slice(i, i + 150).forEach(function (c) { var p = sc2PersonneRestauree_(c, nomDuGroupe, rnParNom); p.etag = parRn[c.resourceName].etag; lot[c.resourceName] = p; });
      var r = sc2ApiCall_('https://people.googleapis.com/v1/people:batchUpdateContacts', { method: 'post', contentType: 'application/json', headers: sc2AuthHeader_(token),
        payload: JSON.stringify({ contacts: lot, updateMask: SC2_CHAMPS_LECTURE, readMask: 'names' }) });
      if (r.error || r._parseError) bilan.erreurs.push('Restauration lot ' + (i / 150 + 1) + ' : ' + (r.error ? r.error.message : 'réponse non-JSON'));
      else bilan.restaurees += Object.keys(lot).length;
    }
    for (var j = 0; j < aCreer.length; j += 150) {
      var cr = aCreer.slice(j, j + 150).map(function (c) { return { contactPerson: sc2PersonneRestauree_(c, nomDuGroupe, rnParNom) }; });
      var r2 = sc2ApiCall_('https://people.googleapis.com/v1/people:batchCreateContacts', { method: 'post', contentType: 'application/json', headers: sc2AuthHeader_(token),
        payload: JSON.stringify({ contacts: cr, readMask: 'names' }) });
      if (r2.error || r2._parseError) bilan.erreurs.push('Recréation lot ' + (j / 150 + 1) + ' : ' + (r2.error ? r2.error.message : 'réponse non-JSON'));
      else bilan.recreees += cr.length;
      Utilities.sleep(1000);
    }
    // Fiches créées APRÈS la sauvegarde par la synchro (portant un libellé) → retirées. Les contacts ajoutés à la main sans libellé restent.
    var aRetirer = maintenant.filter(function (c) {
      return !sauves[c.resourceName] && (c.memberships || []).some(function (m) {
        var rn = m.contactGroupMembership && m.contactGroupMembership.contactGroupResourceName;
        return rn && SC2_GROUPES_SYSTEME.indexOf(rn.split('/')[1]) === -1;
      });
    }).map(function (c) { return c.resourceName; });
    for (var k = 0; k < aRetirer.length; k += 400) {
      var r3 = sc2ApiCall_('https://people.googleapis.com/v1/people:batchDeleteContacts', { method: 'post', contentType: 'application/json', headers: sc2AuthHeader_(token),
        payload: JSON.stringify({ resourceNames: aRetirer.slice(k, k + 400) }) });
      if (r3.error || r3._parseError) bilan.erreurs.push('Retrait fiches créées depuis : ' + (r3.error ? r3.error.message : 'réponse non-JSON'));
      else bilan.retirees += Math.min(400, aRetirer.length - k);
    }
  }
  var ws = sc2SauvFeuille_(), ids = ws.getLastRow() > 1 ? ws.getRange(2, 3, ws.getLastRow() - 1, 1).getValues() : [];
  for (var n = 0; n < ids.length; n++) if (ids[n][0] === fileId) { ws.getRange(n + 2, 7, 1, 2).setValues([[new Date(), par || '']]); break; }
  return bilan;
}

// Annuaire Workspace : sauvegarde des numéros AVANT correction
function sc2SauvegarderAnnuaire_(entrees) {
  var d = new Date(), tag = Utilities.formatDate(d, 'Europe/Paris', 'yyyyMMdd-HHmmss');
  var f = sc2SauvDossier_().createFile('annuaire_' + tag + '.json', JSON.stringify({ type: 'annuaire', date: d.toISOString(), entrees: entrees }), 'application/json');
  sc2SauvFeuille_().appendRow([d, 'Annuaire Workspace', f.getId(), entrees.length, 'correction des téléphones', 'annuaire', '', '']);
  return f.getId();
}

// ═════════════ Remise à plat complète (à lancer une fois depuis l'éditeur) ═════════════
// 1. Annuaire Workspace : un seul numéro (celui de l'étudiant) sur chaque profil @hecg.fr — sauvegardé avant.
// 2. Les 8 comptes : sauvegarde intégrale → une fiche par personne (fiches de diffusion fusionnées,
//    doublons à la corbeille) → un numéro par fiche → tous les libellés sur la fiche unique.
function remiseAPlatContacts_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ec = _pilAnnuaireTel_(ss);
  if (ec.length) {
    var res = [];
    for (var i = 0; i < ec.length; i += 60) res = res.concat(_pilAnnuaireCorriger_(ss, ec.slice(i, i + 60).map(function (x) { return x.email; }), 'Remise à plat contacts'));
    Logger.log('Annuaire : ' + res.filter(function (x) { return x.ok; }).length + '/' + ec.length + ' profil(s) ramené(s) à un seul numéro.');
  } else Logger.log('Annuaire : aucun profil à corriger.');
  PropertiesService.getScriptProperties().setProperty('SC2_REMISE_IDX', '0');
  remiseAPlatContactsSuite();
}
// Un compte par exécution (limite Apps Script de 6 min), enchaînées par déclencheur unique d'1 min.
function remiseAPlatContactsSuite() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'remiseAPlatContactsSuite') ScriptApp.deleteTrigger(t); });
  var props = PropertiesService.getScriptProperties(), idx = parseInt(props.getProperty('SC2_REMISE_IDX') || '0', 10);
  if (idx >= SC2_TARGET_USERS.length) return;
  var compte = SC2_TARGET_USERS[idx], ss = SpreadsheetApp.getActiveSpreadsheet();
  props.setProperty('SC2_REMISE_IDX', String(idx + 1));
  if (idx + 1 < SC2_TARGET_USERS.length) { try { ScriptApp.newTrigger('remiseAPlatContactsSuite').timeBased().after(60 * 1000).create(); } catch (eT) { Logger.log('(enchaînement automatique impossible : relancer remiseAPlatContactsSuite pour le compte suivant)'); } }
  var crm = sc2PersonnesCrm_(ss);
  SC2_DERNIER_BILAN = null;
  Logger.log('➡️ Remise à plat ' + compte + ' (' + (idx + 1) + '/' + SC2_TARGET_USERS.length + ')');
  sc2SyncCompteComplet_(compte, crm, Date.now() + 290000);
  var b = SC2_DERNIER_BILAN || {};
  try { logAction_('Remise à plat contacts', '', 'Modification', 'Pilotage Workspace — contacts Google', compte, 'Sauvegarde intégrale puis : ' + (b.diffusionSupprimees || 0) + ' fiche(s) de diffusion fusionnée(s), ' + (b.supprimes || 0) + ' doublon(s) à la corbeille, ' + (b.telCorriges || 0) + ' fiche(s) ramenée(s) à 1 numéro, ' + (b.telRetires || 0) + ' n° CRM retiré(s) d’autres fiches' + ((b.erreurs || []).length ? ' — erreurs : ' + b.erreurs.join(' ; ') : '')); } catch (e) {}
}

// ═════════════ Listes de diffusion @hecg.fr (demande direction 2026-11-27) ═════════════
// Lance la mise en place des fiches « 📧 Liste <libellé> » compte par compte (1er compte tout de suite ;
// les suivants : relancer remiseAPlatContactsSuite, le projet n'ayant plus de déclencheur disponible).
function listesDiffusionDemarrer() {
  PropertiesService.getScriptProperties().setProperty('SC2_REMISE_IDX', '0');
  remiseAPlatContactsSuite();
  inspecterListesDiffusion_();
}
// Contrôle d'un compte : fiches liste (adresses, téléphones visibles y compris issus des profils) et
// fiches personnes portant encore un libellé de diffusion.
function inspecterListesDiffusion_(compte) {
  compte = compte || 'm.mokhtari@hecg.fr';
  var token = sc2GetToken_(compte), grp = {}, listes = 0, avecTel = 0, persoAvecLib = 0, persoEtHecg = 0, exemples = [];
  sc2ApiCall_('https://people.googleapis.com/v1/contactGroups?pageSize=1000', { headers: sc2AuthHeader_(token) }).contactGroups.forEach(function (g) { grp[g.resourceName] = g.name; });
  var url = 'https://people.googleapis.com/v1/people/me/connections?pageSize=1000&personFields=names,phoneNumbers,emailAddresses,memberships,userDefined', page = null;
  do {
    var d = sc2ApiCall_(url + (page ? '&pageToken=' + encodeURIComponent(page) : ''), { headers: sc2AuthHeader_(token) });
    (d.connections || []).forEach(function (c) {
      var libs = (c.memberships || []).map(function (x) { var r = x.contactGroupMembership && x.contactGroupMembership.contactGroupResourceName; return grp[r] || ''; }).filter(Boolean);
      var nom = ((c.names || [])[0] || {}).displayName || '';
      var mails = sc2DuContact_(c.emailAddresses).map(function (e) { return e.value; });
      if (!sc2EstContactDiffusion_(c) && mails.some(function (m) { return /@hecg\.fr$/i.test(m); }) && mails.some(function (m) { return !/@hecg\.fr$/i.test(m); })) persoEtHecg++;
      if (sc2EstContactDiffusion_(c)) {
        listes++;
        var tels = (c.phoneNumbers || []).map(function (p) { return p.value + ' [' + ((p.metadata && p.metadata.source && p.metadata.source.type) || '?') + ']'; });
        if (tels.length) avecTel++;
        var nonHecg = mails.filter(function (m) { return !/@hecg\.fr$/i.test(m); });
        Logger.log('📧 ' + nom + ' | ' + mails.length + ' adresse(s)' + (nonHecg.length ? ' | ⚠️ hors @hecg.fr : ' + nonHecg.join(', ') : '') + ' | libellés : ' + libs.join(', ') + (tels.length ? ' | ⚠️ tél visibles : ' + tels.join(', ') : ''));
      } else if (libs.some(function (l) { return /^HECG(_|$)|^FORM-/.test(l); }) && mails.some(function (m) { return !/@hecg\.fr$/i.test(m); })) { persoAvecLib++; if (exemples.length < 10) exemples.push(nom + ' (' + libs.join(', ') + ')'); }
    });
    page = d.nextPageToken;
  } while (page);
  Logger.log(compte + ' : ' + listes + ' fiche(s) liste, ' + avecTel + ' avec un téléphone visible, ' + persoAvecLib + ' fiche(s) personne portant encore un libellé HECG/FORM-, ' + persoEtHecg + ' fiche(s) personne mêlant adresse perso et @hecg.fr' + (exemples.length ? ' ex. ' + exemples.join(' ; ') : ''));
}

// ═════════════ Listes supprimées (décision direction 2026-11-30) ═════════════
// « HECG_Formateurs » perturbait Gmail (suggestion « 📧 Liste HECG_Formateurs ») : plus de fiche Contacts,
// plus de libellé, plus de groupe Workspace liste-hecg-formateurs@hecg.fr. La synchro ne les recrée plus.
var SC2_LISTES_MASQUEES = ['HECG_Formateurs'];
function retirerListesMasquees_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), bilan = [];
  SC2_TARGET_USERS.forEach(function (compte) {
    try {
      var h = sc2AuthHeader_(sc2GetToken_(compte)), suppr = [], grpSuppr = 0, page = null;
      var url = 'https://people.googleapis.com/v1/people/me/connections?pageSize=1000&personFields=names,userDefined';
      do {
        var d = sc2ApiCall_(url + (page ? '&pageToken=' + encodeURIComponent(page) : ''), { headers: h });
        (d.connections || []).forEach(function (c) {
          var k = ((c.userDefined || []).filter(function (u) { return u.key === 'HECG_DIFFUSION_ID'; })[0] || {}).value || '';
          var nom = ((c.names || [])[0] || {}).displayName || '';
          if (SC2_LISTES_MASQUEES.some(function (l) { return k === 'LISTE_' + l || k.indexOf('LISTE_' + l + '_') === 0 || (/Liste/.test(nom) && nom.indexOf(l) !== -1); })) suppr.push(c.resourceName);
        });
        page = d.nextPageToken;
      } while (page);
      suppr.forEach(function (rn) { sc2ApiCall_('https://people.googleapis.com/v1/' + rn + ':deleteContact', { method: 'delete', headers: h }); });
      (sc2ApiCall_('https://people.googleapis.com/v1/contactGroups?pageSize=1000', { headers: h }).contactGroups || []).forEach(function (g) {
        if (g.groupType === 'USER_CONTACT_GROUP' && SC2_LISTES_MASQUEES.indexOf(g.name) !== -1) {
          sc2ApiCall_('https://people.googleapis.com/v1/' + g.resourceName + '?deleteContacts=false', { method: 'delete', headers: h }); grpSuppr++;
        }
      });
      bilan.push(compte + ' : ' + suppr.length + ' fiche(s) liste supprimée(s), ' + grpSuppr + ' libellé(s) supprimé(s)');
    } catch (e) { bilan.push(compte + ' : ERREUR ' + e.message); }
  });
  // Groupe Workspace (Gmail le suggère aussi par son nom « Liste HECG_Formateurs ») — membres sauvegardés avant
  var groupes = SC2_LISTES_MASQUEES.map(function (l) { return 'liste-' + _pilSlug_(l) + '@' + PIL_DOMAINE; }), gr = [];
  groupes.forEach(function (g) {
    try { _wsFetch_('get', '/groups/' + encodeURIComponent(g)); gr = gr.concat(_pilSupprimerGroupes_(ss, [g], 'Direction (listes supprimées)')); }
    catch (eG) { gr.push({ groupe: g, ok: true, detail: /\(404\)/.test(eG.message) ? 'déjà absent' : eG.message }); }
  });
  bilan.push('Groupes Workspace : ' + gr.map(function (r) { return r.groupe + ' ' + (r.ok ? r.detail : 'ÉCHEC ' + r.detail); }).join(' ; '));
  Logger.log(bilan.join(String.fromCharCode(10)));
  try { logAction_('Direction', '', 'Suppression', 'Contacts — listes de diffusion', SC2_LISTES_MASQUEES.join(', '), 'Liste supprimée de Gmail (fiches, libellés, groupe Workspace) — ' + bilan.join(' | ')); } catch (eL) {}
}

// Contrôle (lecture seule) : libellés d'un compte, nombre de fiches et d'adresses @hecg.fr / perso par libellé.
function etatLibellesContacts_(compte) {
  compte = compte || 'm.mokhtari@hecg.fr';
  var h = sc2AuthHeader_(sc2GetToken_(compte)), grp = {}, st = {}, page = null, nl = String.fromCharCode(10);
  (sc2ApiCall_('https://people.googleapis.com/v1/contactGroups?pageSize=1000', { headers: h }).contactGroups || []).forEach(function (g) { if (g.groupType === 'USER_CONTACT_GROUP') { grp[g.resourceName] = g.name; st[g.name] = { fiches: 0, hecg: 0, perso: 0, ex: [] }; } });
  var url = 'https://people.googleapis.com/v1/people/me/connections?pageSize=1000&personFields=names,emailAddresses,memberships,userDefined';
  do {
    var d = sc2ApiCall_(url + (page ? '&pageToken=' + encodeURIComponent(page) : ''), { headers: h });
    (d.connections || []).forEach(function (c) {
      var mails = sc2DuContact_(c.emailAddresses).map(function (e) { return String(e.value || '').toLowerCase(); });
      (c.memberships || []).forEach(function (m) {
        var n = grp[(m.contactGroupMembership || {}).contactGroupResourceName]; if (!n) return;
        var s = st[n]; s.fiches++;
        mails.forEach(function (x) { if (/@hecg\.fr$/.test(x)) { s.hecg++; if (s.ex.length < 3 && !sc2EstContactDiffusion_(c)) s.ex.push(x); } else s.perso++; });
      });
    });
    page = d.nextPageToken;
  } while (page);
  Logger.log(compte + ' — ' + Object.keys(st).length + ' libellé(s)' + nl + Object.keys(st).sort().map(function (n) { var s = st[n]; return n + ' : ' + s.fiches + ' fiche(s), ' + s.perso + ' adresse(s) perso, ' + s.hecg + ' @hecg.fr' + (s.ex.length ? ' ex. ' + s.ex.join(', ') : ''); }).join(nl));
  var P = sc2PersonnesCrm_(SpreadsheetApp.getActiveSpreadsheet(), {});
  Logger.log('Après la nouvelle règle : ' + P.sansMailPerso.length + ' fiche(s) personne sans aucune adresse perso :' + nl + P.sansMailPerso.join(nl));
}

// ═════════════ Ajustements manuels des libellés (Pilotage Workspace › Libellés, 2026-12-01) ═════════════
// Une ligne = « ajouter » ou « retirer » une adresse d'un libellé ; la dernière décision pour (libellé, adresse)
// est la seule active (les précédentes passent à Actif = NON). Libellés HECG / HECG_… / FORM-… : adresses @hecg.fr
// uniquement (fiche @hecg.fr de la personne) ; autres libellés : la personne du CRM portant l'adresse reçoit / perd le libellé.
var SC2_AJ_FEUILLE = 'LIBELLES_AJUSTEMENTS', SC2_AJ_H = ['Date', 'Par', 'Libellé', 'Adresse', 'Action', 'Note', 'Actif'];
function sc2EstLibDiffusion_(l) { return /^HECG(_|$)|^FORM-/.test(String(l || '')); }
function sc2Ajustements_(ss) {
  var ws = (ss || SpreadsheetApp.getActiveSpreadsheet()).getSheetByName(SC2_AJ_FEUILLE);
  if (!ws || ws.getLastRow() < 2) return [];
  return ws.getRange(2, 1, ws.getLastRow() - 1, SC2_AJ_H.length).getValues().map(function (r, i) {
    return { ligne: i + 2, date: r[0] instanceof Date ? r[0].toISOString() : String(r[0] || ''), par: String(r[1] || ''), libelle: String(r[2] || '').trim(),
      adresse: String(r[3] || '').trim().toLowerCase(), action: /retir/i.test(String(r[4])) ? 'retirer' : 'ajouter', note: String(r[5] || ''), actif: String(r[6] || '').trim().toUpperCase() !== 'NON' };
  }).filter(function (a) { return a.actif && a.libelle && a.adresse; });
}
function sc2AjusterLibelle_(ss, libelle, adresse, action, note, par) {
  libelle = String(libelle || '').trim(); adresse = String(adresse || '').trim().toLowerCase(); action = action === 'retirer' ? 'retirer' : 'ajouter';
  if (!libelle) throw new Error('Libellé manquant.');
  if (!/^[^@\s]+@[^@\s]+\.[a-z]{2,}$/.test(adresse)) throw new Error('Adresse invalide : ' + adresse);
  if (sc2EstLibDiffusion_(libelle) && action === 'ajouter' && !/@hecg\.fr$/.test(adresse)) throw new Error('Le libellé ' + libelle + ' ne contient que des adresses @hecg.fr.');
  var ws = _pilFeuille_(ss, SC2_AJ_FEUILLE, SC2_AJ_H), n = ws.getLastRow();
  if (n >= 2) ws.getRange(2, 1, n - 1, SC2_AJ_H.length).getValues().forEach(function (r, i) {
    if (String(r[2]).trim() === libelle && String(r[3]).trim().toLowerCase() === adresse && String(r[6]).toUpperCase() !== 'NON') ws.getRange(i + 2, 7).setValue('NON');
  });
  ws.appendRow([new Date(), par, libelle, adresse, action, note || '', 'OUI']);
  try { logAction_(par, '', 'Modification', 'Pilotage Workspace — libellés Contacts', libelle, (action === 'retirer' ? 'Retrait manuel de ' : 'Ajout manuel de ') + adresse + (note ? ' (' + note + ')' : '') + ' — appliqué aux 8 comptes à la prochaine mise à jour des contacts'); } catch (e) {}
}
function sc2AnnulerAjustement_(ss, ligne, par) {
  var ws = ss.getSheetByName(SC2_AJ_FEUILLE); ligne = parseInt(ligne, 10);
  if (!ws || !(ligne >= 2) || ligne > ws.getLastRow()) throw new Error('Ajustement introuvable.');
  var r = ws.getRange(ligne, 1, 1, SC2_AJ_H.length).getValues()[0];
  ws.getRange(ligne, 7).setValue('NON');
  try { logAction_(par, '', 'Modification', 'Pilotage Workspace — libellés Contacts', String(r[2]), 'Ajustement annulé (retour à la règle automatique) : ' + r[4] + ' ' + r[3]); } catch (e) {}
}
// Éditeur : mise à jour immédiate des contacts des 8 comptes (sans attendre 2 h)
function majContactsMaintenant() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), crm = sc2PersonnesCrm_(ss), fin = Date.now() + 25 * 60000;
  SC2_TARGET_USERS.forEach(function (c) {
    if (Date.now() > fin - 60000) { Logger.log('⏰ ' + c + ' : temps écoulé, relancer'); return; }
    if (sc2SyncSuspendue_(c)) { Logger.log('⏸️ ' + c + ' : synchro suspendue'); return; }
    SC2_DERNIER_BILAN = null;
    try { sc2SyncCompteComplet_(c, crm, Math.min(fin, Date.now() + 280000)); Logger.log('✅ ' + c + ' : ' + JSON.stringify(SC2_DERNIER_BILAN || {})); }
    catch (e) { Logger.log('❌ ' + c + ' : ' + e.message); }
  });
}


// ── Pilotage › Libellés (demande direction 2026-12-02) ──
// Effectif de chaque classe dans le CRM (étudiants inscrits / préinscrits / alternants, hors sortis, alumni et prospects),
// avec l'adresse @hecg.fr de chacun : sert à comparer HECG_<classe> et <classe> à l'effectif réel.
function sc2EffectifsClasses_(ss) {
  var d = getSheetSafe_(ss, 'ETUDIANTS').getDataRange().getValues(), out = {};
  for (var i = 1; i < d.length; i++) {
    var classe = sc2NormLabel_(d[i][14]), nom = (String(d[i][3] || '').trim() + ' ' + String(d[i][2] || '').trim()).trim();
    if (!classe || !nom) continue;
    var lab = sc2ClassifierTypoEtudiant_(String(d[i][20] || '').toLowerCase());
    if (lab === 'Prospect' || lab === 'Étudiant Sorti' || lab === 'Alumni') continue;
    var E = out[classe] = out[classe] || { n: 0, etudiants: [] };
    E.n++;
    E.etudiants.push({ nom: nom, mailHecg: String(d[i][26] || '').trim().toLowerCase(), mailPerso: String(d[i][4] || '').trim().toLowerCase() });
  }
  return out;
}

// Lecture RÉELLE des libellés d'un compte Gmail : nombre de fiches par libellé + toute adresse qui ne finit pas
// par @hecg.fr sur une fiche portant un libellé HECG… / FORM-… (alerte).
function sc2LibellesGmail_(compte) {
  if (SC2_TARGET_USERS.indexOf(compte) === -1) throw new Error('Compte non synchronisé : ' + compte);
  var token = sc2GetToken_(compte), grp = {}, page = null;
  do {
    var g = sc2ApiCall_('https://people.googleapis.com/v1/contactGroups?pageSize=1000' + (page ? '&pageToken=' + encodeURIComponent(page) : ''), { headers: sc2AuthHeader_(token) });
    (g.contactGroups || []).forEach(function (x) { if (x.groupType === 'USER_CONTACT_GROUP') grp[x.resourceName] = x.name; });
    page = g.nextPageToken || null;
  } while (page);
  var libs = {}, alertes = [];
  sc2LireContactsExistants_(token).forEach(function (c) {
    var noms = (c.memberships || []).map(function (m) { return m.contactGroupMembership && grp[m.contactGroupMembership.contactGroupResourceName]; }).filter(Boolean);
    if (!noms.length) return;
    var nom = ((c.names || [])[0] || {}).displayName || '';
    var mails = (c.emailAddresses || []).map(function (e) { return String(e.value || '').trim().toLowerCase(); }).filter(Boolean);
    var hors = mails.filter(function (e) { return !/@hecg\.fr$/.test(e); });
    noms.forEach(function (l) {
      var L = libs[l] = libs[l] || { fiches: 0, adresses: {} };
      L.fiches++;
      mails.forEach(function (e) { L.adresses[e] = 1; });
      if (sc2EstLibDiffusion_(l) && (hors.length || !mails.length)) alertes.push({ libelle: l, nom: nom, adresses: hors, sansAdresse: !mails.length });
    });
  });
  var res = {};
  Object.keys(libs).forEach(function (l) { res[l] = { fiches: libs[l].fiches, adresses: Object.keys(libs[l].adresses).length }; });
  return { compte: compte, libelles: res, alertes: alertes, lu: new Date().toISOString() };
}
