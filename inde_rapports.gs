// =============================================================================
// RAPPORTS DE PILOTAGE FIGÉS (PDF + Excel) — complète inde.gs
//  Chaque semaine et chaque mois : fichiers fabriqués ici (sans service externe), archivés dans un dossier
//  Drive privé et la feuille RAPPORTS, jamais réécrits ensuite. Trois portées (« qui ») :
//   "" direction (complet, compte maître seul) ; "*" équipe (chiffres globaux, AUCUN nom) ; réf. d'un membre (son portefeuille).
//  L'identifiant porte la portée : H2027-01-11, H2027-01-11~* , H2027-01-11~REF.
//  _rapDonnees_ (chiffres) → _rapPdf_ / _rapXlsx_ (octets) → _rapCreer_ (archive) → _rapAuto_ (calendrier).
// =============================================================================
var RAP_IND = [["adm", "Préinscrits admis", "Admis", "dossier complet"], ["sui", "Étudiants sans alternance suivis", "Suivis", "échange récent"], ["vis", "Alternants visités en entreprise", "Visités", "depuis la rentrée"],
  ["ate", "Étudiants formés aux trois ateliers", "Ateliers", "sans alternance"], ["cv", "CV présents", "CV", "CRM et CVthèque"], ["ent", "Entreprises contactées ou relancées", "Entreprises", "depuis moins d'un mois"], ["lyc", "Lycées contactés", "Lycées", "dans les secteurs"]];
var RAP_MOIS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"];

// ── Chiffres ────────────────────────────────────────────────────────────────
function _rapMes_(T, r) {
  var B = _indeBilan_(T, r), lim = _indePlus_(T.auj, -30), P = T.ents.filter(function (e) { return e[4] && (!r || e[6] === r); });
  return { adm: [B.admis, B.nouveaux.length], sui: [B.suivis, B.sans.length], vis: [B.visites, B.aVisiter.length], ate: [B.formes, B.sans.length], cv: [B.cvDus.length - B.cvManque.length, B.cvDus.length],
    ent: [P.filter(function (e) { return e[7] && e[7] >= lim; }).length, P.length], lyc: [B.lycContact, B.lycees.length] };
}
function _rapP_(a) { return a && a[1] ? Math.round(100 * a[0] / a[1]) : null; }
function _rapLong_(iso, an) { return +iso.slice(8) + (iso.slice(8) === "01" ? "er" : "") + " " + RAP_MOIS[+iso.slice(5, 7) - 1] + (an ? " " + iso.slice(0, 4) : ""); }
function _rapPeriode_(type, deb, fin) {
  if (type === "mensuel") return RAP_MOIS[+deb.slice(5, 7) - 1].replace(/^./, function (c) { return c.toUpperCase(); }) + " " + deb.slice(0, 4);
  var memeMois = deb.slice(0, 7) === fin.slice(0, 7);
  if (deb === fin) return "Le " + _rapLong_(fin, true);
  return (type === "hebdo" ? "Semaine du " : "Du ") + (memeMois ? _rapLong_(deb).split(" ")[0] : _rapLong_(deb, deb.slice(0, 4) !== fin.slice(0, 4))) + " au " + _rapLong_(fin, true);
}
function _rapListe_() {
  return _indeLire_("RAPPORTS").map(function (r) { return { id: String(r[0]), qui: String(r[0]).split("~")[1] || "", type: String(r[1]), deb: _indeJour_(r[2]), fin: _indeJour_(r[3]), le: String(r[4]), par: String(r[5]), pdf: String(r[6]), xlsx: String(r[7]), mail: String(r[8]), c: _indeJson_(r[9], {}) }; });
}
// Précédent rapport du même type (hors points d'étape), pour mesurer l'évolution
function _rapAvant_(L, type, deb) { return L.filter(function (x) { return x.type === type && x.deb < deb; }).sort(function (a, b) { return a.deb < b.deb ? 1 : -1; })[0]; }

function _rapDonnees_(ss, T, type, deb, fin, pour) {
  pour = pour || ""; var moi = pour === "*" ? "" : pour, R = function (v) { return !moi || v === moi; }, eq = T._eq = T._eq || _indeEquipe_(ss), nom = {}, sec = {}, ent = {}, D = { type: type, deb: deb, fin: fin, periode: _rapPeriode_(type, deb, fin) }, L = _rapListe_().filter(function (x) { return !x.qui; }), av = type === "etape" ? L.filter(function (x) { return x.type !== "etape"; }).pop() : _rapAvant_(L, type, deb);
  var dans = function (j) { return !!j && j >= deb && j <= fin; }, qui = function (r, a) { return nom[r] || a || "Non renseigné"; };
  T.equipe.forEach(function (m) { nom[m.ref] = m.nom; }); T.cfg.secteurs.forEach(function (s) { sec[s.id] = s; }); T.ents.forEach(function (e) { ent[String(e[0]).toUpperCase()] = e; });
  D.titre = { hebdo: "Rapport hebdomadaire", mensuel: "Rapport mensuel", etape: "Point d'étape" }[type];
  D.arrete = Utilities.formatDate(new Date(), "Europe/Paris", "dd/MM/yyyy") + " à " + Utilities.formatDate(new Date(), "Europe/Paris", "HH:mm").replace(":", " h ");
  D.avant = av ? _rapPeriode_(av.type, av.deb, av.fin) : ""; D.pour = pour; D.nomQui = moi ? nom[moi] || moi : pour ? "Toute l'équipe" : ""; D.poste = moi ? (T.cfg.membres.filter(function (m) { return m.ref === moi; })[0] || {}).poste || "" : "";
  // Ce qui s'est passé pendant la période
  var con = T._con = T._con || _indeContacts_(ss, eq), cp = con.tous.filter(function (c) { return dans(c.d) && ent[c.ent] && R(c.ref); }), nE = function (l) { var o = {}; l.forEach(function (c) { o[c.ent] = 1; }); return Object.keys(o).length; };
  var cr = T.creations.filter(function (c) { return dans(c.date) && R(c.ref); }), ok = cr.filter(function (c) { return c.ok; }), mv = T.mvts.filter(function (m) { return dans(m.date) && R(m.resp); }), vi = T.etus.filter(function (e) { return e.visOk && dans(e.vis) && R(e.rv); });
  var lyc = T.lycees.filter(function (l) { return R(l.resp) && (l.s.notes || []).some(function (n) { return n.c && dans(_indeJour_(n.d)); }); }), pr = T.lycees.filter(function (l) { return R(l.resp) && l.s.etat === "Présentation obtenue" && dans(_indeJour_(l.s.datePres)); });
  var g = mv.filter(function (m) { return m.type === "Gain"; }).length, p = mv.filter(function (m) { return m.type === "Perte"; }).length;
  D.act = [["Entreprises contactées", nE(cp)], ["Contacts d'entreprises ajoutés", ok.length], ["Étudiants visités", vi.length], ["Sans alternance contactés", T.etus.filter(function (e) { return e.sit === "sans" && R(e.resp) && dans(e.ech); }).length], ["Alternances gagnées", g], ["Alternances perdues", p], ["Lycées démarchés", lyc.length], ["Présentations en lycée", pr.length]];
  // Situation : équipe, membres, secteurs
  var M0 = _rapMes_(T, moi); D.chiffres = { "": M0 };
  D.ind = RAP_IND.map(function (i) { var a = av && av.c[moi] && av.c[moi][i[0]], q = _rapP_(M0[i[0]]), q0 = _rapP_(a); return { k: i[0], lib: i[1], prec: i[3], n: M0[i[0]][0], t: M0[i[0]][1], p: q, evo: q === null || q0 === null ? null : q - q0 }; });
  var jours = Math.round((new Date(fin + "T12:00:00Z") - new Date(deb + "T12:00:00Z")) / 864e5) + 1, refs = T.cfg.membres.map(function (m) { return m.ref; }).filter(function (r) { return nom[r]; });
  var avA = av && av.c[moi] ? { lib: "le " + (av.type === "mensuel" ? "rapport de " + _rapPeriode_(av.type, av.deb, av.fin).toLowerCase() : "rapport arrêté au " + _indeFr_(av.fin)), v: av.c[moi] } : null, mo = T.cfg.membres.filter(function (m) { return m.ref === moi; })[0] || {}, quand = { hebdo: "sur la semaine", mensuel: "sur le mois", etape: "depuis le début de la période" }[type];
  D.obj = moi ? [ok.length, Math.round((+mo.objectif || 0) * jours / 7), quand] : null; D.cats = _indeCats_(T, moi); D.an = _indeAnalyse_(T, moi, { noms: !!moi, av: avA, obj: D.obj });
  if (!pour) { D.prio = refs.map(function (r) { return { nom: nom[r], axes: _indeAnalyse_(T, r, { noms: true }).axes, cats: _indeCats_(T, r) }; }); }
  D.membres = pour ? [] : refs.map(function (r) {
    var c = T.cfg.membres.filter(function (m) { return m.ref === r; })[0], v = _rapMes_(T, r); D.chiffres[r] = v;
    return { nom: nom[r], poste: c.poste || "", v: v, etus: T.etus.filter(function (e) { return e.resp === r; }).length, crea: ok.filter(function (x) { return x.ref === r; }).length, obj: Math.round((+c.objectif || 0) * jours / 7), cont: nE(cp.filter(function (x) { return x.ref === r; })), vis: vi.filter(function (e) { return e.rv === r; }).length };
  });
  var lim = _indePlus_(T.auj, -30);
  D.secteurs = pour === "*" ? [] : T.cfg.secteurs.filter(function (s) { return R(s.resp); }).map(function (s) {
    var E = T.ents.filter(function (e) { return e[4] === s.id; }), Y = T.lycees.filter(function (l) { return l.sect === s.id; });
    return { nom: s.nom, resp: nom[s.resp] || "Non attribué", n: E.filter(function (e) { return e[7] && e[7] >= lim; }).length, t: E.length, crea: ok.filter(function (c) { return c.sect === s.id; }).length, alt: T.etus.filter(function (e) { return e.sit === "alt" && e.sect === s.id; }).length, lc: Y.filter(function (l) { return l.s.etat && l.s.etat !== "À contacter"; }).length, lt: Y.length };
  });
  // Listes nominatives
  var tri = function (l, i) { return l.sort(function (a, b) { return a[i] < b[i] ? -1 : a[i] > b[i] ? 1 : 0; }); }, nE2 = function (e) { return (e.prenom + " " + e.nom).trim(); }, CA = { physique: "Déplacement", mail: "Mail", tel: "Téléphone" };
  D.mv = tri(mv.map(function (m) { return [m.date, m.etu, m.classe, { Gain: "Gagnée", Perte: "Perdue" }[m.type] || "Changement", m.type === "Perte" ? m.avant : m.apres, qui(m.resp)]; }), 0);
  D.crea = tri(ok.map(function (c) { return [c.date, c.ent, c.contact, (sec[c.sect] || {}).nom || "Hors secteur", qui(c.ref, c.auteur), c.hors ? "Oui" : ""]; }), 0);
  D.cont = tri(cp.map(function (c) { var e = ent[c.ent]; return [c.d, e[1], (sec[e[4]] || {}).nom || "Hors secteur", CA[c.c] || "Échange noté", qui(c.ref, c.a), c.t]; }), 0);
  D.visites = tri(vi.map(function (e) { return [e.vis, nE2(e), e.classe, e.ent, e.visPar || qui(e.rv, e.rvNom)]; }), 0);
  D.relance = T.etus.filter(function (e) { return e.alerteSuivi && R(e.resp); }).map(function (e) { return [qui(e.resp, "À affecter"), nE2(e), e.classe, e.ech || "", e.statut || "Non renseigné"]; }).sort(function (a, b) { return a[0].localeCompare(b[0]) || a[3].localeCompare(b[3]) || a[1].localeCompare(b[1]); });
  D.froides = T.ents.filter(function (e) { return e[4] && R(e[6]) && !(e[7] && e[7] >= lim); }).map(function (e) { return [(sec[e[4]] || {}).nom, qui(e[6], "Non attribué"), e[1], (e[2] + " " + e[3]).trim(), e[7] || ""]; }).sort(function (a, b) { return a[0].localeCompare(b[0], "fr", { numeric: true }) || a[4].localeCompare(b[4]) || a[2].localeCompare(b[2]); });
  if (moi) {   // rapport personnel : ce qu'il reste à faire, nom par nom
    var B = _indeBilan_(T, moi), li = function (l) { return l.filter(Boolean).join(", "); }, parNom = function (a, b) { return a[0].localeCompare(b[0]); };
    D.admR = B.nouveaux.map(function (e) { return [nE2(e), e.classe, li([_indeQOk_(e) ? "" : "questionnaire", e.fiche ? "" : "fiche de positionnement", e.entr ? "" : "rendez-vous"])]; }).filter(function (x) { return x[2]; }).sort(parNom);
    D.visR = B.aVisiter.filter(function (e) { return !e.visOk; }).map(function (e) { return [nE2(e), e.classe, e.ent, e.visPlan || ""]; }).sort(parNom);
    D.ateR = B.sans.map(function (e) { return [nE2(e), e.classe, li([e.cvAt ? "" : "atelier CV", e.liAt ? "" : "atelier LinkedIn", e.crmAt ? "" : "présentation du CRM"])]; }).filter(function (x) { return x[2]; }).sort(parNom);
    D.cvR = B.cvManque.map(function (e) { return [nE2(e), e.classe, li([e.cvCrm ? "" : "CRM", e.cvSite ? "" : "CVthèque"])]; }).sort(parNom);
    D.lycR = B.lycees.filter(function (l) { return !l.s.etat || l.s.etat === "À contacter" || (_indeJour_(l.s.alerte) && _indeJour_(l.s.alerte) <= T.auj); }).map(function (l) { return [l.nom, l.ville, l.s.etat || "À contacter", _indeJour_(l.s.alerte), l.tel || ""]; }).sort(parNom);
  }
  if (pour === "*") ["mv", "crea", "cont", "visites", "relance", "froides"].forEach(function (k) { D[k] = []; });   // aucun nom dans le rapport de l'équipe
  // Rapport mensuel : semaine par semaine
  D.semaines = [];
  if (type === "mensuel") for (var d = _indeLundi_(deb); d <= fin; d = _indePlus_(d, 7)) (function (a, b) {
    var x = function (j) { return j >= a && j <= b; }, h = L.filter(function (r) { return r.type === "hebdo" && r.deb === d; })[0];
    D.semaines.push({ lib: _indeFr_(a).slice(0, 5) + " au " + _indeFr_(b).slice(0, 5), cont: nE(cp.filter(function (c) { return x(c.d); })), crea: ok.filter(function (c) { return x(c.date); }).length, vis: vi.filter(function (e) { return x(e.vis); }).length, gain: mv.filter(function (m) { return m.type === "Gain" && x(m.date); }).length, perte: mv.filter(function (m) { return m.type === "Perte" && x(m.date); }).length, c: h ? h.c[moi] || null : null });
  })(d < deb ? deb : d, _indePlus_(d, 6) > fin ? fin : _indePlus_(d, 6));
  return D;
}

// ── PDF ─────────────────────────────────────────────────────────────────────
var RAP_L = [278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,334,260,334,584];
var RAP_G = [278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,333,333,584,584,584,611,975,722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,722,667,611,722,667,944,667,667,611,333,278,333,584,556,333,556,611,556,611,556,333,611,611,278,278,556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,389,280,389,584];
var RAP_WIN = { "€": 128, "…": 133, "Œ": 140, "‘": 145, "’": 146, "“": 147, "”": 148, "•": 149, "–": 150, "—": 151, "œ": 156 };
function _rapTxt_(s) {
  return String(s == null ? "" : s).replace(/[\u00a0\u202f\u2009\r\n\t]+/g, " ").replace(/−/g, "–").split("").map(function (c) {
    var k = c.charCodeAt(0); if (k >= 32 && k < 127 || k >= 161 && k < 256) return c; if (RAP_WIN[c]) return c;
    var b = c.normalize("NFD").charCodeAt(0); return b >= 32 && b < 127 ? String.fromCharCode(b) : /[\ud800-\udfff\u0300-\u036f\u200b-\u200f\ufe0f]/.test(c) ? "" : "?";
  }).join("");
}
function _rapLarg_(s, t, g) {
  var W = g ? RAP_G : RAP_L, n = 0;
  for (var i = 0; i < s.length; i++) { var c = s[i], k = c.charCodeAt(0); if (k > 126) { k = c.normalize("NFD").charCodeAt(0); if (k > 126) { n += /[—…]/.test(c) ? 1000 : /[Œœ]/.test(c) ? 972 : /[‘’·]/.test(c) ? 278 : 556; continue; } } n += W[k - 32]; }
  return n * t / 1000;
}
function _rapRgb_(h) { return [0, 2, 4].map(function (i) { return (parseInt(h.substr(i, 2), 16) / 255).toFixed(3); }).join(" "); }
function _rapToile_(pied) {
  var P = [], cur = null, K = { y: 0, H: 842, W: 595, M: 42 };
  K.page = function () { cur = []; P.push(cur); K.y = 46; };
  K.rect = function (x, y, w, h, c) { if (w > 0) cur.push(_rapRgb_(c) + " rg " + x.toFixed(2) + " " + (K.H - y - h).toFixed(2) + " " + w.toFixed(2) + " " + h.toFixed(2) + " re f"); };
  K.txt = function (x, y, s, t, o) {
    o = o || {}; s = _rapTxt_(s); if (o.max && _rapLarg_(s, t, o.g) > o.max) { while (s && _rapLarg_(s + "…", t, o.g) > o.max) s = s.slice(0, -1); s = s.replace(/[\s,;:(]+$/, "") + "…"; }
    var w = _rapLarg_(s, t, o.g); if (o.a === "d") x -= w; if (o.a === "c") x -= w / 2;
    cur.push("BT /" + (o.g ? "G" : "L") + " " + t + " Tf " + _rapRgb_(o.c || "1F2937") + " rg " + x.toFixed(2) + " " + (K.H - y).toFixed(2) + " Td (" + s.split("").map(function (c) { return String.fromCharCode(RAP_WIN[c] || c.charCodeAt(0)); }).join("").replace(/([\\()])/g, "\\$1") + ") Tj ET"); return w;
  };
  // Texte sur plusieurs lignes ; K.y est la dernière ligne de base écrite
  K.para = function (x, w, s, t, o) { var l = ""; _rapTxt_(s).split(" ").concat([null]).forEach(function (m) { if (m !== null && (!l || _rapLarg_(l + " " + m, t, o && o.g) <= w)) { l = l ? l + " " + m : m; return; } K.place(t * 1.45); K.y += t * 1.45; K.txt(x, K.y, l, t, o); l = m; }); };
  K.logo = function (x, y, w) { var h = w * RAP_LOGO.h / RAP_LOGO.w; cur.push("q " + w + " 0 0 " + h.toFixed(2) + " " + x + " " + (K.H - y - h).toFixed(2) + " cm /Im Do Q"); };
  K.place = function (h) { if (K.y + h > K.H - 52) K.page(); };
  K.fin = function (titre) {
    P.forEach(function (p, i) { cur = p; K.rect(K.M, K.H - 38, K.W - 2 * K.M, 0.6, "CBD5E1"); K.txt(K.M, K.H - 25, pied, 7.5, { c: "64748B" }); K.txt(K.W - K.M, K.H - 25, "Page " + (i + 1) + " sur " + P.length, 7.5, { c: "64748B", a: "d" }); });
    var o = [], bin = Utilities.base64Decode(RAP_LOGO.b).map(function (b) { return String.fromCharCode(b & 255); }).join("");
    o[1] = "<< /Type /Catalog /Pages 2 0 R /Lang (fr-FR) /ViewerPreferences << /DisplayDocTitle true >> >>"; o[2] = "<< /Type /Pages /Count " + P.length + " /Kids [" + P.map(function (p, i) { return (7 + 2 * i) + " 0 R"; }).join(" ") + "] >>";
    o[3] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"; o[4] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>";
    o[5] = "<< /Type /XObject /Subtype /Image /Width " + RAP_LOGO.w + " /Height " + RAP_LOGO.h + " /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length " + bin.length + " >>\nstream\n" + bin + "\nendstream";
    o[6] = "<< /Title (" + _rapTxt_(titre).replace(/([\\()])/g, "\\$1").replace(/[^\x00-\xff]/g, "'") + ") /Producer (CRM HECG) >>";
    P.forEach(function (p, i) { var s = p.join("\n"); o[7 + 2 * i] = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /L 3 0 R /G 4 0 R >> /XObject << /Im 5 0 R >> >> /Contents " + (8 + 2 * i) + " 0 R >>"; o[8 + 2 * i] = "<< /Length " + s.length + " >>\nstream\n" + s + "\nendstream"; });
    var t = "%PDF-1.4\n%\xe2\xe3\xcf\xd3\n", pos = [];
    for (var n = 1; n < o.length; n++) { pos[n] = t.length; t += n + " 0 obj\n" + o[n] + "\nendobj\n"; }
    var x = t.length; t += "xref\n0 " + o.length + "\n0000000000 65535 f \n"; for (n = 1; n < o.length; n++) t += ("000000000" + pos[n]).slice(-10) + " 00000 n \n";
    return _rapOctets_(t + "trailer\n<< /Size " + o.length + " /Root 1 0 R /Info 6 0 R >>\nstartxref\n" + x + "\n%%EOF\n");
  };
  K.page(); return K;
}
// Google attend des octets signés
function _rapOctets_(s) { var a = new Array(s.length); for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i) & 255; a[i] = c > 127 ? c - 256 : c; } return a; }
function _rapCoul_(p) { return p === null ? "64748B" : p >= 80 ? "15803D" : p >= 50 ? "B45309" : "B91C1C"; }

var RAP_COURT = { adm: "Admission", sui: "Suivi", vis: "Visites", ate: "Ateliers", cv: "CV", ent: "Entreprises", lyc: "Lycées", crea: "Contacts" };
function _rapPdf_(D) {
  var VERT = "2F6F78", CLAIR = "86B1B7", FOND = "EEF5F6", GRIS = "64748B", K = _rapToile_("HECG, " + D.titre.toLowerCase() + (D.pour ? ", " + D.nomQui.replace(/^Toute l'/, "toute l'") : "") + ", " + D.periode.charAt(0).toLowerCase() + D.periode.slice(1) + ". Document interne."), M = K.M, W = K.W - 2 * M;
  function titre(t, s, h) { K.place(h || 90); K.y += 24; K.txt(M, K.y, t, 13, { g: 1, c: VERT }); if (s) { K.y += 13; K.txt(M, K.y, s, 8.5, { c: GRIS, max: W }); } K.y += 9; }
  // cols : [titre, largeur, alignement, type] ; type « p » = [fait, total] affiché en pourcentage avec barre
  function table(cols, rows, vide, max) {
    if (!rows.length) { K.y += 10; K.txt(M, K.y, vide, 9, { c: GRIS }); K.y += 6; return; }
    var reste = max && rows.length > max ? rows.length - max : 0; if (reste) rows = rows.slice(0, max);
    function tete() { K.y += 11; var x = M; cols.forEach(function (c) { K.txt(c[2] ? x + c[1] - 6 : x + (x === M ? 4 : 0), K.y, c[0], 7.8, { g: 1, c: VERT, a: c[2], max: c[1] - 4 }); x += c[1]; }); K.y += 5; K.rect(M, K.y, W, 1.2, CLAIR); }
    K.place(50); tete();
    rows.forEach(function (r, i) {
      if (K.y + 17 > K.H - 52) { K.page(); tete(); }
      if (r.tot) K.rect(M, K.y, W, 17, FOND);
      var x = M; cols.forEach(function (c, j) {
        var v = r[j], bx = c[2] ? x + c[1] - 6 : x + (j ? 0 : 4);
        if (c[3] === "p" || c[3] === "pn") { var p = _rapP_(v), co = c[3] === "pn" ? "334155" : _rapCoul_(p); K.txt(bx, K.y + 10.5, p === null ? (c[3] === "pn" ? "" : "–") : p + " %", 8.8, { g: 1, c: co, a: c[2] }); if (p !== null) { K.rect(x + 8, K.y + 13, c[1] - 14, 1.6, "E2E8F0"); K.rect(x + 8, K.y + 13, (c[1] - 14) * Math.min(100, p) / 100, 1.6, c[3] === "pn" ? CLAIR : co); } }
        else K.txt(bx, K.y + 11.5, c[3] === "d" ? _indeFr_(v) || "Jamais" : c[3] === "dv" ? _indeFr_(v) || "–" : v, 8.6, { a: c[2], g: !!r.tot || c[3] === "g", max: c[1] - 7, c: c[3] === "e" ? (v === "Gagnée" ? "15803D" : v === "Perdue" ? "B91C1C" : "1F2937") : "1F2937" });
        x += c[1];
      });
      K.y += 17; K.rect(M, K.y, W, 0.4, "E2E8F0");
    });
    if (reste) { K.y += 13; K.txt(M + 4, K.y, "Et " + reste + " autre" + (reste > 1 ? "s" : "") + " : liste complète dans le fichier Excel.", 8.5, { c: GRIS }); }
  }
  // En-tête
  K.logo(K.W - M - 62, 34, 62); K.y = 62; K.txt(M, K.y, D.titre, 25, { g: 1, c: VERT }); if (D.pour) { K.y += 24; K.txt(M, K.y, D.nomQui, 16, { g: 1, max: W - 90 }); if (D.poste) { K.y += 14; K.txt(M, K.y, D.poste, 9.5, { c: GRIS, max: W - 90 }); } } K.y += 21; K.txt(M, K.y, D.periode, 13); K.y += 15; K.txt(M, K.y, "Situation arrêtée le " + D.arrete + (D.avant ? ". Évolution par rapport à : " + D.avant.charAt(0).toLowerCase() + D.avant.slice(1) : ""), 8.5, { c: GRIS, max: W - 80 });
  K.y += 14;
  // Synthèse, points forts, axes et conseils
  titre("Synthèse"); K.para(M, W, D.an.texte, 10);
  if (D.an.forts.length) { titre("Points forts", "", 60); D.an.forts.forEach(function (x) { K.place(16); K.rect(M + 1, K.y + 6.5, 4, 4, "15803D"); K.para(M + 13, W - 13, x, 9.5); }); }
  if (D.an.axes.length) {
    titre("Axes de progression et conseils", "Du plus urgent au plus avancé.", 110);
    D.an.axes.forEach(function (a, i) { K.place(58); if (i) K.rect(M, K.y + 7, W, 0.4, "E2E8F0"); K.y += i ? 22 : 12; K.txt(M, K.y, a.p + " %", 13, { g: 1, c: _rapCoul_(a.p) }); var w = K.txt(M + 46, K.y, a.t, 10.5, { g: 1 }); K.txt(M + 54 + w, K.y, a.r, 9.5, { c: _rapCoul_(a.p) }); K.y += 1; K.para(M + 46, W - 46, a.c, 9.2, { c: "475569" }); });
  }
  // Où en est l'équipe
  titre(D.pour && D.pour !== "*" ? "Avancement" : "Où en est l'équipe", "", 120);
  D.ind.forEach(function (i) {
    var fort = i.k === "ent"; if (fort) K.rect(M, K.y, W, 27, FOND);
    K.txt(M + 6, K.y + 12, i.lib, 10, { g: 1, max: 206 }); K.txt(M + 6, K.y + 22, i.prec, 7.8, { c: GRIS });
    var bx = M + 218, bw = 150; K.rect(bx, K.y + 10, bw, 8, "E2E8F0"); if (i.p) K.rect(bx, K.y + 10, bw * i.p / 100, 8, _rapCoul_(i.p));
    K.txt(bx + bw + 46, K.y + 18, i.p === null ? "–" : i.p + " %", 13, { g: 1, a: "d", c: _rapCoul_(i.p) }); K.txt(bx + bw + 54, K.y + 17.5, i.t ? i.n + " sur " + i.t : "Aucun concerné", 8.6, { c: "334155" });
    if (i.evo !== null) K.txt(M + W - 4, K.y + 17.5, i.evo ? (i.evo > 0 ? "+" : "–") + Math.abs(i.evo) + " pt" + (Math.abs(i.evo) > 1 ? "s" : "") : "Stable", 8.6, { g: 1, a: "d", c: i.evo > 0 ? "15803D" : i.evo < 0 ? "B91C1C" : GRIS });
    K.y += 27; K.rect(M, K.y, W, 0.4, "E2E8F0");
  });
  // Activité
  titre({ hebdo: "Pendant la semaine", mensuel: "Pendant le mois", etape: "Depuis le début de la période" }[D.type]);
  K.y += 6; var lw = W / 4; D.act.forEach(function (a, i) { var x = M + (i % 4) * lw, y = K.y + Math.floor(i / 4) * 50; K.rect(x, y, 2, 36, CLAIR); K.txt(x + 10, y + 18, String(a[1]), 20, { g: 1, c: VERT }); K.txt(x + 10, y + 32, a[0], 8, { c: "334155", max: lw - 12 }); }); K.y += 96;
  if (D.semaines.length) {
    titre("Semaine par semaine", "Activité de chaque semaine, limitée aux jours du mois.");
    table([["Semaine", 132], ["Entreprises contactées", 90, "d"], ["Contacts ajoutés", 75, "d"], ["Visites", 60, "d"], ["Alternances +", 78, "d"], ["Alternances –", 76, "d"]], D.semaines.map(function (s) { return [s.lib, s.cont, s.crea, s.vis, s.gain, s.perte]; }));
    var av = D.semaines.filter(function (s) { return s.c; });
    if (av.length > 1) { titre("Avancement à la fin de chaque semaine", "D'après les rapports hebdomadaires archivés."); table([["Semaine", 105]].concat(RAP_IND.map(function (i) { return [i[2], 58, "d", "p"]; })), av.map(function (s) { return [s.lib].concat(RAP_IND.map(function (i) { return s.c[i[0]]; })); })); }
  }
  // Tous les indicateurs, par catégorie
  titre("Tous les indicateurs", "Les mêmes chiffres que dans " + (D.pour ? "l'onglet Objectifs." : "le tableau de pilotage."), 130);
  D.cats.forEach(function (g, i) {
    var l = g.l.concat(g.k === "entreprises" && D.obj && D.obj[1] ? [["Contacts ajoutés " + D.obj[2] + ", sur l'objectif", D.obj[0], D.obj[1]]] : []);
    if (g.j && !g.j[1] && !l.some(function (x) { return x[1]; })) return; K.place(Math.min(34 + 17 * l.length, 200)); if (i) K.y += 10;
    table([[g.t, 301], ["Nombre", 70, "d"], ["Sur", 60, "d"], ["Part", 80, "d", "pn"]], l.map(function (x) { return [x[0], String(x[1]), x[2] ? String(x[2]) : "", x[2] ? [x[1], x[2]] : null]; }));
  });
  if (D.pour === "*") return K.fin(D.titre + " de l'équipe, " + D.periode);
  var perso = !!D.pour;
  // Membres
  if (!perso) {
  titre("Où en est chacun", "Part du portefeuille à jour. Entreprises : contactées ou relancées depuis moins d'un mois, sur le total de leurs secteurs.", 120);
  table([["Membre", 105]].concat(RAP_IND.map(function (i) { return [i[2], 58, "d", "p"]; })), D.membres.map(function (m) { return [m.nom].concat(RAP_IND.map(function (i) { return m.v[i[0]]; })); }), "Aucun membre suivi : à désigner dans Réglages, Équipe.");
  titre("Activité de chacun", D.type === "hebdo" ? "Pendant la semaine." : "Pendant la période.");
  table([["Membre", 151], ["Étudiants", 80, "d"], ["Entreprises contactées", 95, "d"], ["Contacts ajoutés", 80, "d"], ["Objectif", 50, "d"], ["Visites", 55, "d"]], D.membres.map(function (m) { return [m.nom, m.etus, m.cont, m.crea, m.obj || "–", m.vis]; }), "Aucun membre suivi.");
  titre("Priorités de chacun", "Le détail et les conseils sont dans le rapport personnel de chaque membre et dans le fichier Excel.", 120);
  table([["Membre", 121], ["Première priorité", 195], ["Deuxième priorité", 195]], D.prio.map(function (m) { var a = function (i) { var x = m.axes[i]; return x ? RAP_COURT[x.k] + " " + x.p + " %, " + x.r : "–"; }; return [m.nom, a(0), a(1)]; }), "Aucun membre suivi.");
  }
  // Secteurs
  var S = D.secteurs.filter(function (s) { return s.t || s.lt; }), so = function (k) { return S.reduce(function (n, s) { return n + s[k]; }, 0); }, tot = ["Ensemble des secteurs", "", so("n") + " sur " + so("t"), [so("n"), so("t")], so("crea"), so("alt"), so("lc") + " sur " + so("lt")]; tot.tot = 1;
  titre("Entreprises et lycées par secteur", "Contactées : échange noté depuis moins d'un mois, sur les entreprises de la base HECG. Lycées : contactés sur total.", 120);
  table([["Secteur", 116], ["Responsable", 100], ["Contactées", 70, "d"], ["Part", 55, "d", "p"], ["Ajoutés", 50, "d"], ["Alternants", 55, "d"], ["Lycées", 65, "d"]], S.map(function (s) { return [s.nom, s.resp, s.n + " sur " + s.t, [s.n, s.t], s.crea, s.alt, s.lc + " sur " + s.lt]; }).concat(S.length ? [tot] : []), "Aucune entreprise dans les secteurs.");
  // Rapport personnel : ce qu'il reste à faire
  if (perso) {
    titre("Étudiants à contacter en priorité", "Sans alternance et sans note récente du responsable dans leur carnet."); table([["Étudiant", 190, "", "g"], ["Classe", 110], ["Dernier échange", 96, "", "d"], ["Statut", 115]], D.relance.map(function (x) { return x.slice(1); }), "Aucun : tous les étudiants sans alternance sont suivis.", 60);
    titre("Admissions à compléter"); table([["Préinscrit", 160, "", "g"], ["Classe", 91], ["Il manque", 260]], D.admR, "Aucune : tous les dossiers sont complets.", 60);
    titre("Alternants à visiter"); table([["Étudiant", 160, "", "g"], ["Classe", 91], ["Entreprise", 170], ["Rendez-vous prévu", 90, "", "dv"]], D.visR, "Aucun : tous les alternants ont été visités.", 60);
    titre("Ateliers à faire suivre"); table([["Étudiant", 160, "", "g"], ["Classe", 91], ["Il manque", 260]], D.ateR, "Aucun : tous les étudiants sont formés.", 60);
    titre("CV à récupérer"); table([["Étudiant", 160, "", "g"], ["Classe", 91], ["Absent de", 260]], D.cvR, "Aucun CV manquant.", 40);
    titre("Entreprises à relancer", "Aucun échange depuis un mois ou plus."); table([["Entreprise", 200, "", "g"], ["Secteur", 105], ["Ville", 125], ["Dernier échange", 81, "", "d"]], D.froides.map(function (x) { return [x[2], x[0], x[3], x[4]]; }), "Aucune : toutes ont été contactées.", 40);
    titre("Lycées à contacter ou à rappeler"); table([["Lycée", 200, "", "g"], ["Ville", 90], ["État", 78], ["Rappel", 60, "", "dv"], ["Téléphone", 83]], D.lycR.map(function (x) { return x; }), "Aucun : tous les lycées ont été contactés.", 40);
  }
  // Listes
  titre("Mouvements d'alternance"); table([["Date", 56, "", "d"], ["Étudiant", 130, "", "g"], ["Classe", 75], ["Alternance", 62, "", "e"], ["Entreprise", 108], ["Responsable", 80]], D.mv, "Aucun mouvement sur la période.", 60);
  titre("Contacts d'entreprises ajoutés"); table([["Date", 56, "", "d"], ["Entreprise", 150, "", "g"], ["Contact", 110], ["Secteur", 95], ["Ajouté par", 100]], D.crea, "Aucun contact validé sur la période.", 60);
  titre("Visites en entreprise"); table([["Date", 56, "", "d"], ["Étudiant", 140, "", "g"], ["Classe", 80], ["Entreprise", 135], ["Par", 100]], D.visites, "Aucune visite honorée sur la période.", 60);
  if (!perso) titre("Étudiants à contacter en priorité", "Sans alternance et sans note récente du responsable dans leur carnet."); if (!perso) table([["Responsable", 115], ["Étudiant", 150, "", "g"], ["Classe", 85], ["Dernier échange", 76, "", "d"], ["Statut", 85]], D.relance, "Aucun : tous les étudiants sans alternance sont suivis.", D.type === "mensuel" ? 120 : 60);
  return K.fin(D.titre + (perso ? ", " + D.nomQui + ", " : " ") + D.periode);
}

// ── Excel ───────────────────────────────────────────────────────────────────
function _rapUtf8_(s) { return unescape(encodeURIComponent(s)); }
function _rapCrc_(s) { var T = _rapCrc_.t; if (!T) { T = _rapCrc_.t = []; for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; T[n] = c; } } var r = -1; for (var i = 0; i < s.length; i++) r = T[(r ^ s.charCodeAt(i)) & 255] ^ (r >>> 8); return (r ^ -1) >>> 0; }
function _rapZip_(F) {
  var n2 = function (v) { return String.fromCharCode(v & 255, v >>> 8 & 255); }, n4 = function (v) { return n2(v & 65535) + n2(v >>> 16); }, a = [], c = [], pos = 0;
  F.forEach(function (f) { var d = _rapUtf8_(f[1]), e = n2(20) + n2(0x800) + n2(0) + n2(0) + n2(0x5C21) + n4(_rapCrc_(d)) + n4(d.length) + n4(d.length) + n2(f[0].length) + n2(0), l = "PK\x03\x04" + e + f[0] + d; a.push(l); c.push("PK\x01\x02" + n2(20) + e + n2(0) + n2(0) + n2(0) + n4(0) + n4(pos) + f[0]); pos += l.length; });
  var C = c.join(""); return _rapOctets_(a.join("") + C + "PK\x05\x06" + n2(0) + n2(0) + n2(F.length) + n2(F.length) + n4(C.length) + n4(pos) + n2(0));
}
function _rapXlsx_(D) {
  var X = function (s) { return _indeH_(String(s == null ? "" : s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, "").replace(/[\ud800-\udbff](?![\udc00-\udfff])|(^|[^\ud800-\udbff])[\udc00-\udfff]/g, "$1").slice(0, 32000)); };
  var col = function (i) { return (i > 25 ? String.fromCharCode(64 + Math.floor(i / 26)) : "") + String.fromCharCode(65 + i % 26); }, ST = { t: 4, n: 5, p: 6, d: 7, g: 8 };
  // cols : [titre, largeur, type]
  var F = [];
  function feuille(nom, sous, cols, rows) { F.push({ nom: nom, sous: sous, cols: cols, rows: rows }); }
  var pc = function (a) { return a && a[1] ? a[0] / a[1] : null; }, axe = function (a) { return [a.t, a.r, a.n, a.tot, pc([a.n, a.tot]), a.c]; }, cle = function (t) { return t.replace(/ dans (son|les?) secteurs?.*/, " dans"); }, perso = D.pour && D.pour !== "*";
  feuille("Synthèse", "Situation arrêtée le " + D.arrete + (D.avant ? ". Évolution par rapport à : " + D.avant : ""), [["Indicateur", 44, "g"], ["Précision", 26, "t"], ["Fait", 10, "n"], ["Total", 10, "n"], ["Part", 12, "p"], ["Évolution (points)", 18, "n"]], D.ind.map(function (i) { return [i.lib, i.prec, i.n, i.t, pc([i.n, i.t]), i.evo]; }));
  feuille("Priorités", "Axes de progression, du plus urgent au plus avancé, et conseils", (D.pour ? [] : [["Membre", 26, "g"]]).concat([["Axe de progression", 38, "g"], ["Reste à faire", 20, "t"], ["Fait", 9, "n"], ["Total", 9, "n"], ["Part", 11, "p"], ["Conseil", 95, "t"]]), D.pour ? D.an.axes.map(axe) : D.an.axes.map(function (a) { return ["Toute l'équipe"].concat(axe(a)); }).concat(D.prio.reduce(function (l, m) { return l.concat(m.axes.map(function (a) { return [m.nom].concat(axe(a)); })); }, [])));
  feuille("Indicateurs", "Tous les indicateurs, par catégorie", [["Catégorie", 34, "t"], ["Indicateur", 46, "g"], [D.pour ? "Nombre" : "Équipe", 11, "n"], ["Sur", 11, "n"], ["Part", 12, "p"]].concat(D.pour ? [] : D.prio.map(function (m) { return [m.nom, 15, "n"]; })), D.cats.reduce(function (l, g) { return l.concat(g.l.map(function (x) { return [g.t, x[0], x[1], x[2], x[2] ? pc([x[1], x[2]]) : null].concat(D.pour ? [] : D.prio.map(function (m) { var c = m.cats.filter(function (y) { return y.k === g.k; })[0].l.filter(function (y) { return cle(y[0]) === cle(x[0]); })[0]; return c ? c[1] : 0; })); })); }, []));
  feuille("Activité", "Ce qui s'est passé pendant la période", [["Activité", 44, "g"], ["Nombre", 12, "n"]], D.act);
  var cm = [["Membre", 28, "g"], ["Poste", 34, "t"], ["Étudiants", 11, "n"]]; RAP_IND.forEach(function (i) { cm.push([i[2] + " : fait", 13, "n"], [i[2] + " : total", 13, "n"], [i[2] + " : part", 13, "p"]); }); cm.push(["Entreprises contactées sur la période", 20, "n"], ["Contacts ajoutés", 12, "n"], ["Objectif de contacts", 12, "n"], ["Visites sur la période", 13, "n"]);
  if (!D.pour) feuille("Par membre", "Avancement du portefeuille et activité de chacun", cm, D.membres.map(function (m) { var l = [m.nom, m.poste, m.etus]; RAP_IND.forEach(function (i) { var v = m.v[i[0]]; l.push(v[0], v[1], pc(v)); }); return l.concat([m.cont, m.crea, m.obj || null, m.vis]); }));
  if (D.pour !== "*") feuille("Par secteur", "Contactées : échange ou démarche noté depuis moins d'un mois", [["Secteur", 26, "g"], ["Responsable", 26, "t"], ["Entreprises contactées", 14, "n"], ["Entreprises référencées", 14, "n"], ["Part", 12, "p"], ["Contacts ajoutés sur la période", 17, "n"], ["Alternants", 12, "n"], ["Lycées contactés", 12, "n"], ["Lycées", 10, "n"], ["Part", 12, "p"]], D.secteurs.map(function (s) { return [s.nom, s.resp, s.n, s.t, pc([s.n, s.t]), s.crea, s.alt, s.lc, s.lt, pc([s.lc, s.lt])]; }));
  if (D.semaines.length) feuille("Semaine par semaine", "Activité, puis avancement relevé dans chaque rapport hebdomadaire", [["Semaine", 20, "g"], ["Entreprises contactées", 14, "n"], ["Contacts ajoutés", 12, "n"], ["Visites", 10, "n"], ["Alternances gagnées", 13, "n"], ["Alternances perdues", 13, "n"]].concat(RAP_IND.map(function (i) { return [i[2], 13, "p"]; })), D.semaines.map(function (s) { return [s.lib, s.cont, s.crea, s.vis, s.gain, s.perte].concat(RAP_IND.map(function (i) { return s.c ? pc(s.c[i[0]]) : null; })); }));
  if (D.pour !== "*") {
  feuille("Entreprises contactées", "Échanges et démarches notés pendant la période", [["Date", 12, "d"], ["Entreprise", 36, "g"], ["Secteur", 24, "t"], ["Moyen", 16, "t"], ["Par", 24, "t"], ["Compte rendu", 70, "t"]], D.cont);
  feuille("Entreprises à relancer", "Aucun échange depuis un mois ou plus", [["Secteur", 24, "t"], ["Responsable", 24, "t"], ["Entreprise", 40, "g"], ["Ville", 28, "t"], ["Dernier échange", 14, "d"]], D.froides);
  feuille("Contacts ajoutés", "Avec SIRET et code postal, sans doublon", [["Date", 12, "d"], ["Entreprise", 36, "g"], ["Contact", 28, "t"], ["Secteur", 24, "t"], ["Ajouté par", 24, "t"], ["Hors de son secteur", 14, "t"]], D.crea);
  feuille("Mouvements", "Alternances gagnées, perdues ou changées", [["Date", 12, "d"], ["Étudiant", 30, "g"], ["Classe", 16, "t"], ["Alternance", 14, "t"], ["Entreprise", 36, "t"], ["Responsable", 24, "t"]], D.mv);
  feuille("Visites", "Visites honorées pendant la période", [["Date", 12, "d"], ["Étudiant", 30, "g"], ["Classe", 16, "t"], ["Entreprise", 36, "t"], ["Par", 24, "t"]], D.visites);
  feuille("Étudiants à contacter", "Sans alternance et sans échange récent", [["Responsable", 24, "t"], ["Étudiant", 30, "g"], ["Classe", 16, "t"], ["Dernier échange", 14, "d"], ["Statut", 22, "t"]], D.relance);
  }
  if (perso) {
    feuille("Admissions à compléter", "Préinscrits dont le dossier est incomplet", [["Préinscrit", 32, "g"], ["Classe", 16, "t"], ["Il manque", 60, "t"]], D.admR);
    feuille("Alternants à visiter", "Aucune visite honorée cette année scolaire", [["Étudiant", 32, "g"], ["Classe", 16, "t"], ["Entreprise", 38, "t"], ["Rendez-vous prévu", 16, "d"]], D.visR);
    feuille("Ateliers à faire suivre", "Étudiants sans alternance", [["Étudiant", 32, "g"], ["Classe", 16, "t"], ["Il manque", 60, "t"]], D.ateR);
    feuille("CV à récupérer", "CV absents du CRM ou de la CVthèque", [["Étudiant", 32, "g"], ["Classe", 16, "t"], ["Absent de", 26, "t"]], D.cvR);
    feuille("Lycées à contacter", "Jamais contactés, ou rappel arrivé à échéance", [["Lycée", 44, "g"], ["Ville", 24, "t"], ["État", 20, "t"], ["Rappel", 14, "d"], ["Téléphone", 18, "t"]], D.lycR);
  }
  var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  var txt = function (r, s, v) { return '<c r="' + r + '" s="' + s + '" t="inlineStr"><is><t xml:space="preserve">' + X(v) + "</t></is></c>"; };
  var Z = [["[Content_Types].xml", xml + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + F.map(function (f, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join("") + "</Types>"],
    ["_rels/.rels", xml + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + R + '/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ["xl/workbook.xml", xml + "<workbook " + ns + ' xmlns:r="' + R + '"><sheets>' + F.map(function (f, i) { return '<sheet name="' + X(f.nom) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join("") + "</sheets><definedNames>" + F.map(function (f, i) { return f.rows.length ? '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">\'' + X(f.nom) + "'!$A$4:$" + col(f.cols.length - 1) + "$" + (4 + f.rows.length) + "</definedName>" : ""; }).join("") + F.map(function (f, i) { return '<definedName name="_xlnm.Print_Titles" localSheetId="' + i + '">\'' + X(f.nom) + "'!$4:$4</definedName>"; }).join("") + "</definedNames></workbook>"],
    ["xl/_rels/workbook.xml.rels", xml + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + F.map(function (f, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="' + R + '/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join("") + '<Relationship Id="rId' + (F.length + 1) + '" Type="' + R + '/styles" Target="styles.xml"/></Relationships>'],
    ["xl/styles.xml", xml + "<styleSheet " + ns + '><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts><fonts count="5"><font><sz val="11"/><color rgb="FF1F2937"/><name val="Calibri"/></font><font><b/><sz val="18"/><color rgb="FF2F6F78"/><name val="Calibri"/></font><font><sz val="10"/><color rgb="FF64748B"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FF1F2937"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2F6F78"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFE2E8F0"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="10">'
      + [[0, 0, 0, 0, ""], [0, 1, 0, 0, ""], [0, 2, 0, 0, ""], [0, 3, 2, 0, '<alignment vertical="center" wrapText="1"/>'], [0, 0, 0, 1, '<alignment vertical="top" wrapText="1"/>'], [3, 0, 0, 1, '<alignment vertical="top"/>'], [9, 4, 0, 1, '<alignment vertical="top"/>'], [164, 0, 0, 1, '<alignment horizontal="left" vertical="top"/>'], [0, 4, 0, 1, '<alignment vertical="top" wrapText="1"/>'], [0, 3, 2, 0, '<alignment horizontal="right" vertical="center" wrapText="1"/>']].map(function (s) { return '<xf numFmtId="' + s[0] + '" fontId="' + s[1] + '" fillId="' + s[2] + '" borderId="' + s[3] + '" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"' + (s[4] ? ' applyAlignment="1">' + s[4] + "</xf>" : "/>"); }).join("") + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>']];
  F.forEach(function (f, i) {
    var n = f.rows.length, L = ['<row r="1" ht="28" customHeight="1">' + txt("A1", 1, D.titre + (D.pour ? ", " + D.nomQui : "") + ", " + D.periode.charAt(0).toLowerCase() + D.periode.slice(1)) + "</row>", '<row r="2">' + txt("A2", 2, f.sous) + "</row>", '<row r="4" ht="' + (f.cols.some(function (c) { return c[0].length > c[1]; }) ? 48 : 22) + '" customHeight="1">' + f.cols.map(function (c, j) { return txt(col(j) + "4", c[2] === "n" || c[2] === "p" ? 9 : 3, c[0]); }).join("") + "</row>"];
    f.rows.forEach(function (r, k) {
      L.push('<row r="' + (k + 5) + '">' + f.cols.map(function (c, j) {
        var v = r[j], a = col(j) + (k + 5), s = ST[c[2]];
        if (v === null || v === undefined || v === "") return '<c r="' + a + '" s="' + s + '"/>';
        if (c[2] === "d") return '<c r="' + a + '" s="7"><v>' + Math.round((Date.UTC(+v.slice(0, 4), +v.slice(5, 7) - 1, +v.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 864e5) + "</v></c>";
        return c[2] === "n" || c[2] === "p" ? '<c r="' + a + '" s="' + s + '"><v>' + (+v) + "</v></c>" : txt(a, s, v);
      }).join("") + "</row>");
    });
    if (!n) L.push('<row r="5">' + txt("A5", 2, "Aucun élément sur la période.") + "</row>");
    var pr = 0, bar = n ? f.cols.map(function (c, j) { return c[2] === "p" ? '<conditionalFormatting sqref="' + col(j) + "5:" + col(j) + (n + 4) + '"><cfRule type="dataBar" priority="' + (++pr) + '"><dataBar><cfvo type="num" val="0"/><cfvo type="num" val="1"/><color rgb="FF86B1B7"/></dataBar></cfRule></conditionalFormatting>' : ""; }).join("") : "";
    Z.push(["xl/worksheets/sheet" + (i + 1) + ".xml", xml + "<worksheet " + ns + '><sheetPr><tabColor rgb="FF86B1B7"/><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0"' + (i ? "" : ' tabSelected="1"') + ' workbookViewId="0"><pane' + (f.nom === "Par membre" ? ' xSplit="1" topLeftCell="B5" activePane="bottomRight"' : ' topLeftCell="A5" activePane="bottomLeft"') + ' ySplit="4" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>' + f.cols.map(function (c, j) { return '<col min="' + (j + 1) + '" max="' + (j + 1) + '" width="' + c[1] + '" customWidth="1"/>'; }).join("") + "</cols><sheetData>" + L.join("") + "</sheetData>" + (n ? '<autoFilter ref="A4:' + col(f.cols.length - 1) + (n + 4) + '"/>' : "") + bar + '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>']);
  });
  return _rapZip_(Z);
}

// ── Archive, envoi et calendrier ────────────────────────────────────────────
var RAP_MIME = { pdf: "application/pdf", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" };
function _rapFichiers_(D) {
  var n = "HECG " + D.titre + (D.pour === "*" ? " Équipe" : D.pour ? " " + D.nomQui.replace(/[\\\/:*?"<>|]/g, "") : "") + " " + (D.type === "mensuel" ? D.deb.slice(0, 7) : D.deb + " au " + D.fin);
  return { pdf: Utilities.newBlob(_rapPdf_(D), RAP_MIME.pdf, n + ".pdf"), xlsx: Utilities.newBlob(_rapXlsx_(D), RAP_MIME.xlsx, n + ".xlsx") };
}
function _rapDossier_() {
  var pr = PropertiesService.getScriptProperties(), id = pr.getProperty("INDE_DRIVE_RAP");
  if (id) try { return DriveApp.getFolderById(id); } catch (e) {}
  var f = DriveApp.createFolder("CRM HECG — Rapports de pilotage (privé)"); pr.setProperty("INDE_DRIVE_RAP", f.getId()); return f;
}
function _rapId_(type, deb, qui) { return (type === "hebdo" ? "H" : type === "mensuel" ? "M" : "E") + deb + (type === "etape" ? "_" + Date.now() : "") + (qui ? "~" + qui : ""); }
function _rapCreer_(ss, T, type, deb, fin, par, qui) {
  qui = qui || ""; var id = _rapId_(type, deb, qui), x = type === "etape" ? null : _rapListe_().filter(function (r) { return r.id === id; })[0]; if (x) return x;   // figé : jamais refait
  T = T || _indeTableau_(ss);
  var D = _rapDonnees_(ss, T, type, deb, fin, qui), F = _rapFichiers_(D), dos = _rapDossier_(), a = dos.createFile(F.pdf).getId(), b = dos.createFile(F.xlsx).getId(), c = T.cfg.mails.membre, m = T.cfg.membres.filter(function (y) { return y.ref === qui; })[0];
  var st = type === "etape" || (qui && !(INDE_ACTIF && c.actif && c.rapports && (!m || m.mail !== false))) ? "Non envoyé" : "";
  _indePoser_("RAPPORTS", id, [id, type, deb, fin, Utilities.formatDate(new Date(), "Europe/Paris", "dd/MM/yyyy HH:mm"), par, a, b, st, JSON.stringify(D.chiffres)]);
  _indeJournal_(par, "Rapport archivé", D.titre + (qui ? ", " + D.nomQui : "") + ", " + D.periode);
  return { id: id, qui: qui, type: type, deb: deb, fin: fin, pdf: a, xlsx: b, mail: st };
}
// Membres ayant un portefeuille : un rapport personnel chacun
function _rapQui_(T) {
  return T.cfg.membres.map(function (m) { return m.ref; }).filter(function (r) { return T.equipe.some(function (m) { return m.ref === r; }) && (T.secteurs.some(function (s) { return s.resp === r; }) || T.etus.some(function (e) { return e.resp === r || e.rv === r; }) || T.lycees.some(function (l) { return l.resp === r; })); });
}
// Crée les rapports manquants d'une période. null si le temps manque (limite Google : 6 min) : les rapports déjà faits sont gardés, la suite au relevé suivant.
function _rapLot_(ss, T, type, B, quis, t0) {
  var L = _rapListe_(), o = {};
  for (var i = 0; i < quis.length; i++) {
    var id = _rapId_(type, B[0], quis[i]), x = L.filter(function (r) { return r.id === id; })[0];
    if (!x) { if (Date.now() - t0 > 180000) return null; x = _rapCreer_(ss, T, type, B[0], B[1], "Automatique", quis[i]); }
    o[quis[i]] = x;
  }
  return o;
}
function _rapPieces_(ids) { return ids.map(function (i) { return DriveApp.getFileById(i).getBlob(); }); }
// Pièces jointes d'un mail d'essai : fabriquées sur le moment, non archivées
function _rapExemple_(ss, T, ref) {
  var b = _rapBornes_("hebdo", T.auj), r = T.equipe.some(function (m) { return m.ref === ref; }) ? ref : (T.equipe[0] || {}).ref, a = _rapFichiers_(_rapDonnees_(ss, T, "hebdo", b[0], b[1], r)), e = _rapFichiers_(_rapDonnees_(ss, T, "hebdo", b[0], b[1], "*"));
  return [a.pdf, a.xlsx, e.pdf];
}
function _rapMail_(T, type, deb, fin) {
  var P = _rapPeriode_(type, deb, fin), t = type === "mensuel" ? "Rapport mensuel" : "Rapport hebdomadaire", an = _indeAnalyse_(T, "", { av: _indeAvant_(T, "") }), nom = {}; T.equipe.forEach(function (m) { nom[m.ref] = m.nom; });
  var ch = _rapQui_(T).map(function (r) { var A = _indeAnalyse_(T, r, {}).axes.slice(0, 2); return '<tr><td style="padding:7px 12px 7px 0;border-bottom:1px solid #e2e8f0;vertical-align:top"><b>' + _indeH_(nom[r]) + '</b></td><td style="padding:7px 0;border-bottom:1px solid #e2e8f0">' + (A.length ? A.map(function (a) { return _indeH_(RAP_COURT[a.k] + " " + a.p + " %, " + a.r); }).join("<br>") : "À jour") + "</td></tr>"; }).join("");
  return { objet: t + ", " + P.charAt(0).toLowerCase() + P.slice(1), html: _indeCadre_(t, "<p>" + _indeH_(P) + "</p>" + _indeCorpsMail_(T, "", an, { max: 7, milieu: ch ? '<h3 style="font-size:16px;color:#1A4E8A;margin:26px 0 8px">Priorités de chacun</h3><table style="width:100%;border-collapse:collapse;font-size:14px">' + ch + "</table>" : "" })
    + '<p>En pièces jointes : le rapport complet (PDF et Excel), le rapport de l\'équipe et celui de chaque membre (PDF). Tous sont archivés, avec leur version Excel, dans l\'onglet Rapports.</p><p><a href="' + INDE_URL + 'tableau_pilotage.html" style="color:#1A4E8A;font-weight:bold">Ouvrir le tableau de pilotage</a></p>') };
}
// Mail mensuel d'un membre (les rapports de la semaine partent avec le mail d'avancement, voir _indeMailsAuto_)
function _rapMailMois_(T, m, B) {
  var P = _rapPeriode_("mensuel", B[0], B[1]), an = _indeAnalyse_(T, m.ref, { noms: true, av: _indeAvant_(T, m.ref) });
  return { objet: "Votre rapport mensuel, " + P.toLowerCase(), html: _indeCadre_("Votre rapport mensuel", "<p>Bonjour " + _indeH_(m.nom.split(" ")[0]) + ",</p><p>Voici votre bilan de " + _indeH_(P.toLowerCase()) + ".</p>" + _indeCorpsMail_(T, m.ref, an, { blocs: T.cfg.mails.membre.blocs })
    + "<p>En pièces jointes : votre rapport détaillé du mois (PDF et Excel) et le rapport de l'équipe.</p><p><a href=\"" + INDE_URL + 'objectifs.html" style="color:#1A4E8A;font-weight:bold">Ouvrir mes objectifs</a></p>') };
}
// Dernière semaine et dernier mois terminés
function _rapBornes_(type, auj) {
  if (type === "hebdo") { var f = _indePlus_(_indeLundi_(auj), -1); return [_indePlus_(f, -6), f]; }
  var g = _indePlus_(auj.slice(0, 8) + "01", -1); return [g.slice(0, 8) + "01", g];
}
// Renvoie false si le temps a manqué : rien n'est envoyé tant que tous les rapports de la période ne sont pas prêts
function _rapAuto_(ss, cfg, now, t0) {
  var c = cfg.mails.rapport, cm = cfg.mails.membre, auj = _indeJour_(now), h = +Utilities.formatDate(now, "Europe/Paris", "H"), T = null, fini = true; if (!c.actif) return true;
  ["hebdo", "mensuel"].forEach(function (type) {
    var B = _rapBornes_(type, auj), le = type === "hebdo" ? _indePlus_(_indeLundi_(auj), (+c.jour || 1) - 1) : auj.slice(0, 8) + "01"; if (!fini || B[1] < cfg.debut || auj < le || (auj === le && h < +c.heure)) return;   // un rapport manqué part au relevé suivant
    var id = _rapId_(type, B[0], ""), x = _rapListe_().filter(function (r) { return r.id === id; })[0]; if (x && x.mail) return;
    T = T || _indeTableau_(ss); var quis = _rapQui_(T), J = _rapLot_(ss, T, type, B, ["", "*"].concat(quis), t0 || Date.now()); if (!J) { fini = false; return; }
    var m = _rapMail_(T, type, B[0], B[1]), dit = "Envoyé le " + _indeFr_(auj);
    _indeEnvoyer_(INDE_MAITRE, m.objet, m.html, _rapPieces_([J[""].pdf, J[""].xlsx, J["*"].pdf].concat(quis.map(function (r) { return J[r].pdf; })))); _rapNoter_(id, dit);
    if (type !== "mensuel" || !INDE_ACTIF || !cm.actif || !cm.rapports) return;
    var n = 0; T.cfg.membres.forEach(function (q) {
      var y = T.equipe.filter(function (e) { return e.ref === q.ref; })[0]; if (!y || q.mail === false || !J[q.ref]) return;
      try { var M = _rapMailMois_(T, y, B); _indeEnvoyer_(y.email, M.objet, M.html, _rapPieces_([J[q.ref].pdf, J[q.ref].xlsx, J["*"].pdf])); _rapNoter_(J[q.ref].id, dit); n++; } catch (e) { _indeJournal_("Automatique", "Mail non envoyé", y.nom + " : " + e); }
    });
    if (n) _rapNoter_(J["*"].id, dit);
  });
  return fini;
}
function _rapNoter_(id, mail) { var d = _indeLire_("RAPPORTS"); for (var i = 0; i < d.length; i++) if (String(d[i][0]) === id) _indeWs_("RAPPORTS").getRange(i + 2, 9, 1, 1).setValues([[mail]]); }
// Demandes de l'onglet Rapports (compte maître seulement, contrôlé par _indeAcces_)
function _rapApi_(op, p, ss) {
  if (op === "rapports") { var cfg = _indeCfg_(); return { success: true, debut: cfg.debut, r: cfg.mails.rapport, liste: _rapListe_().map(function (x) { delete x.pdf; delete x.xlsx; x.e = x.c[""] || {}; delete x.c; return x; }).reverse() }; }
  if (op === "rapportFichier") {
    var x = _rapListe_().filter(function (r) { return r.id === String(p.id || ""); })[0], f = p.f === "xlsx" ? "xlsx" : "pdf"; if (!x) throw new Error("Rapport introuvable.");
    var b = DriveApp.getFileById(x[f]).getBlob(); return { success: true, nom: b.getName(), type: RAP_MIME[f], b64: Utilities.base64Encode(b.getBytes()) };
  }
  var qui = String(p.qui || ""); if (qui && qui !== "*" && !_indeEquipe_(ss).liste.some(function (m) { return m.ref === qui; })) throw new Error("Membre introuvable.");
  var auj = _indeAuj_(), deb = p.periode === "mois" ? auj.slice(0, 8) + "01" : _indeLundi_(auj);
  return { success: true, id: _indeVerrou_(function () { return _rapCreer_(ss, null, "etape", deb, auj, String(p.nomAuteur || "Direction"), qui).id; }) };
}

// Logo HECG (JPEG)
var RAP_LOGO = { w: 300, h: 318, b: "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" };
