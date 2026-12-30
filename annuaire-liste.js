/* Page Entreprises : onglet « Toutes les entreprises des secteurs » (registre INSEE, dossier annuaire/).
   La liste vient de fichiers publics, sans passer par la feuille Partenariat, qui reste légère ;
   une vraie fiche HECG est créée à la demande, une par une ou par lot (action importInsee, cabinets.gs). */
(function () {
  var A = window.HecgAnnuaire, D = null, idx = null, V = [], nb = 100, choix = {}, enCours = false, $ = function (i) { return document.getElementById(i); }, esc = A.esc, norm = A.norm, f = function (n) { return n.toLocaleString('fr-FR'); };
  var u = JSON.parse(localStorage.getItem('user') || '{}'), MAX = u.role === 'Administrateur' ? 500 : 50, ch = 'px-3 py-2 bg-white border border-slate-300 rounded-xl text-sm text-slate-700', bt = 'px-4 py-2 rounded-xl text-sm font-bold ';
  var lire = function (url) { return fetch(url).then(function (r) { if (!r.ok) throw new Error(r.status); return r.json(); }); }, base = [$('partnersGrid'), $('mapContainer')];
  var z = document.createElement('div'); z.innerHTML = '<div class="flex flex-wrap gap-2 mb-6" role="tablist" aria-label="Liste affichée"><button role="tab" id="ogHecg" class="' + bt + '">Base HECG</button><button role="tab" id="ogInsee" class="' + bt + '">Toutes les entreprises des secteurs</button></div>' +
    '<section id="insee" class="hidden mb-8"><p class="text-sm text-slate-600 mb-3">Établissements ouverts employant au moins un salarié dans les secteurs HECG, d’après l’INSEE. Créez la fiche HECG de ceux que vous démarchez pour y noter contacts et échanges.</p>' +
    '<div class="flex flex-wrap gap-2 mb-3"><input id="inQ" type="search" aria-label="Rechercher" placeholder="Nom, SIRET, adresse…" class="' + ch + '" style="min-width:240px;flex:1"><input id="inCp" aria-label="Code postal ou ville" placeholder="Code postal ou ville" class="' + ch + '">' +
    '<select id="inFam" aria-label="Activité" class="' + ch + '"><option value="">Toutes les activités</option>' + A.familles.map(function (x) { return '<option value="' + x[0] + '">' + x[1] + '</option>'; }).join('') + '</select>' +
    '<select id="inEf" aria-label="Effectif" class="' + ch + '"><option value="">Toutes les tailles</option><option value="03">6 salariés et plus</option><option value="11">10 salariés et plus</option><option value="12">20 salariés et plus</option><option value="21">50 salariés et plus</option></select>' +
    '<select id="inB" aria-label="Présence dans la base HECG" class="' + ch + '"><option value="">Avec ou sans fiche HECG</option><option value="n">Sans fiche HECG</option><option value="o">Avec une fiche HECG</option></select></div>' +
    '<div class="flex flex-wrap items-center gap-2 mb-3"><span id="inN" role="status" class="text-sm font-bold text-slate-700" style="margin-right:auto"></span><button id="inX" class="' + bt + 'bg-white border border-slate-300 text-slate-700">Exporter la liste</button><button id="inC" class="' + bt + 'bg-[#1A4E8A] text-white">Créer les fiches cochées</button></div>' +
    '<div class="bg-white border border-slate-200 rounded-2xl" style="overflow-x:auto"><table class="w-full text-sm text-left" style="min-width:920px"><thead><tr class="text-slate-500 border-b border-slate-200"><th class="p-3" style="width:36px"><input type="checkbox" id="inT" aria-label="Cocher les entreprises affichées"></th><th class="p-3">Entreprise</th><th class="p-3">SIRET</th><th class="p-3">Adresse</th><th class="p-3">Code postal</th><th class="p-3">Ville</th><th class="p-3">Activité</th><th class="p-3">Effectif</th><th class="p-3">Fiche HECG</th></tr></thead><tbody id="inL"></tbody></table></div><div class="text-center mt-4"><button id="inP" class="' + bt + 'bg-white border border-slate-300 text-slate-700">Afficher 100 de plus</button></div></section>';
  $('loader').parentNode.insertBefore(z, $('loader'));
  var fi = $('searchInput').closest('.flex.flex-wrap'), aide = document.createElement('p'); aide.className = 'text-sm text-slate-600 mb-4 hidden'; $('loader').parentNode.insertBefore(aide, $('loader'));

  function onglet(insee) {
    [['ogHecg', !insee], ['ogInsee', insee]].forEach(function (x) { $(x[0]).className = bt + (x[1] ? 'bg-[#1A4E8A] text-white' : 'bg-white border border-slate-300 text-slate-700'); $(x[0]).setAttribute('aria-selected', x[1]); });
    $('insee').classList.toggle('hidden', !insee); fi.style.display = insee ? 'none' : ''; base.concat([$('adrAlertBanner'), aide]).forEach(function (e) { e.style.display = insee ? 'none' : ''; });
    if (insee) charger(); else suggerer();
  }
  async function charger() {
    if (D) return filtrer(); if (enCours) return; enCours = true; $('inN').textContent = 'Chargement de la liste…';
    try {
      idx = idx || await lire('annuaire/index.json?v=1'); var cps = Object.keys(idx.cp), T = [], fait = 0, suite = cps.slice();
      await Promise.all([0, 1, 2, 3, 4, 5, 6, 7].map(async function () { while (suite.length) { var c = suite.shift(), l = await lire('annuaire/' + c + '.json?v=' + idx.maj); l.forEach(function (e) { e.cp = c; e.v = norm(e[3]); e.n = norm(e[1] + ' ' + e[2] + ' ' + c + ' ' + e[3]) + ' ' + e[0]; }); T.push(l); fait++; $('inN').textContent = 'Chargement de la liste… ' + Math.round(100 * fait / cps.length) + ' %'; } }));
      D = [].concat.apply([], T); D.forEach(function (e) { e.k = /^[a-z0-9à-ÿ]/i.test(e[1]) ? 0 : 1; }); D.sort(function (a, b) { return a.k - b.k || a[1].localeCompare(b[1], 'fr', { sensitivity: 'base' }); }); filtrer();
    } catch (e) { console.error(e); $('inN').textContent = 'Liste indisponible. Rechargez la page pour réessayer.'; }
    enCours = false;
  }
  // Fiches HECG existantes, par SIRET ou par nom et code postal
  function connues() { var o = {}; (allPartners || []).forEach(function (p) { var s = String(p.siret || '').replace(/\D/g, ''); if (s) o[s] = p.id; if (p.cp) o[norm(p.nom) + '|' + p.cp] = p.id; }); return o; }
  function filtrer() {
    if (!D) return; var K = connues(), q = norm($('inQ').value).split(' ').filter(Boolean), sr = $('inQ').value.replace(/\s/g, ''), c = $('inCp').value.trim(), lc = /^[\d\s,;]+$/.test(c) && /[,;\s]/.test(c) ? c.split(/[,;\s]+/).filter(Boolean) : null, cv = norm(c), fam = (A.familles.find(function (x) { return x[0] === $('inFam').value; }) || [])[2], ef = $('inEf').value, b = $('inB').value;
    if (/^\d{9,14}$/.test(sr)) q = [sr]; if (/^\d+$/.test(c)) cv = '';
    V = D.filter(function (e) { e.id = K[e[0]] || K[norm(e[1]) + '|' + e.cp] || ''; return q.every(function (m) { return e.n.indexOf(m) !== -1; }) && (!c || (lc ? lc.indexOf(e.cp) !== -1 : cv ? e.v.indexOf(cv) !== -1 : e.cp.indexOf(c) === 0)) && (!fam || fam.test(e[6])) && (!ef || e[7] >= ef) && (!b || (b === 'o') === !!e.id); });
    nb = 100; dessiner();
  }
  function dessiner() {
    $('inN').textContent = f(V.length) + ' entreprise' + (V.length > 1 ? 's' : '') + (V.length < D.length ? ' sur ' + f(D.length) : '');
    $('inL').innerHTML = V.slice(0, nb).map(function (e) { var td = '<td class="p-3 align-top text-slate-700">'; return '<tr class="border-b border-slate-100">' + td + (e.id ? '' : '<input type="checkbox" data-s="' + e[0] + '" aria-label="Cocher ' + esc(e[1]) + '"' + (choix[e[0]] ? ' checked' : '') + '>') + '</td>' + td + '<b class="text-slate-900">' + esc(e[1]) + '</b></td>' + td + '<span style="white-space:nowrap">' + e[0].replace(/^(\d{3})(\d{3})(\d{3})/, '$1 $2 $3 ') + '</span></td>' + td + esc(e[2]) + '</td>' + td + e.cp + '</td>' + td + esc(e[3]) + '</td>' + td + esc(A.activite(e[6])) + '</td>' + td + esc(A.effectifs[e[7]] || '') + '</td>' + td + (e.id ? '<a class="font-bold text-[#1A4E8A] underline" href="dossier_partenaire.html?id=' + encodeURIComponent(e.id) + '">Ouvrir</a>' : '<button class="font-bold text-[#1A4E8A] underline" data-c="' + e[0] + '">Créer</button>') + '</td></tr>'; }).join('') || '<tr><td colspan="9" class="p-8 text-center text-slate-500">Aucune entreprise avec ces filtres.</td></tr>';
    $('inP').style.display = V.length > nb ? '' : 'none'; $('inT').checked = false; compter();
  }
  function compter() { var n = Object.keys(choix).length; $('inC').textContent = n ? 'Créer ' + n + ' fiche' + (n > 1 ? 's' : '') + ' HECG' : 'Créer les fiches cochées'; $('inC').disabled = !n; $('inC').style.opacity = n ? 1 : .5; }
  async function creer(sirets, b, ouvrir) {
    if (sirets.length > MAX) { $('inN').textContent = 'Au plus ' + MAX + ' fiches à la fois : décochez-en ' + (sirets.length - MAX) + '.'; return; }
    var t = b.textContent, s = {}; sirets.forEach(function (x) { s[x] = 1; }); b.disabled = true; b.textContent = 'Création…';
    try {
      var r = await apiPost({ action: 'importInsee', entreprises: D.filter(function (e) { return s[e[0]]; }).map(function (e) { return { siret: e[0], nom: e[1], adresse: e[2], cp: e.cp, ville: e[3], lat: e[4], lon: e[5], naf: e[6], activite: A.activite(e[6]), effectif: e[7] }; }) });
      if (!r.success) throw new Error(r.message);
      if (ouvrir) { location.href = 'dossier_partenaire.html?id=' + encodeURIComponent(r.ids[sirets[0]]); return; }
      choix = {}; D.forEach(function (e) { if (r.ids[e[0]] && !(allPartners || []).some(function (p) { return p.id === r.ids[e[0]]; })) allPartners.push({ id: r.ids[e[0]], nom: e[1], adresse: e[2], cp: e.cp, ville: e[3], lat: e[4], lon: e[5], siret: e[0], adrStatut: 'SIRENE', contacts: [], alternants: [], score: 0 }); });
      var garde = nb; filtrer(); nb = garde; dessiner(); titres(); $('inN').textContent = r.crees + ' fiche' + (r.crees > 1 ? 's créées' : ' créée') + (r.presents ? ', ' + r.presents + ' déjà dans la base' : '') + '.'; _fetchPartnersFresh().then(titres).catch(function () {});
    } catch (e) { $('inN').textContent = 'Création impossible : ' + (e.message || e); }
    b.disabled = false; b.textContent = t; compter();
  }
  function exporter() {
    var c = function (v) { v = String(v == null ? '' : v); return '"' + (/^[=+\-@]/.test(v) ? "'" + v : v).replace(/"/g, '""') + '"'; };
    var t = 'Entreprise;SIRET;Adresse;Code postal;Ville;Activité;Code NAF;Effectif;Fiche HECG\n' + V.map(function (e) { return [c(e[1]), '="' + e[0] + '"', c(e[2]), '="' + e.cp + '"', c(e[3]), c(A.activite(e[6])), c(e[6]), c(A.effectifs[e[7]]), c(e.id)].join(';'); }).join('\n');
    var a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['\ufeff' + t], { type: 'text/csv;charset=utf-8' })); a.download = 'Entreprises_secteurs_HECG.csv'; a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); }, 60000);
  }
  function titres() { $('ogHecg').textContent = 'Base HECG' + ((allPartners || []).length ? ' (' + f(allPartners.length) + ')' : ''); if (idx) $('ogInsee').textContent = 'Toutes les entreprises des secteurs (' + f(idx.total) + ')'; }
  // Une recherche dans la base HECG propose de continuer dans la liste complète
  function suggerer() {
    var q = $('searchInput').value.trim(); titres(); aide.classList.toggle('hidden', q.length < 3); if (q.length < 3) return;
    aide.innerHTML = 'Vous ne trouvez pas ? <button class="font-bold text-[#1A4E8A] underline">Chercher « ' + esc(q) + ' » parmi toutes les entreprises des secteurs</button>'; aide.querySelector('button').onclick = function () { $('inQ').value = q; onglet(true); };
  }
  var min = 0, tard = function () { clearTimeout(min); min = setTimeout(filtrer, 200); };
  $('ogHecg').onclick = function () { onglet(false); }; $('ogInsee').onclick = function () { onglet(true); };
  ['inQ', 'inCp'].forEach(function (i) { $(i).oninput = tard; }); ['inFam', 'inEf', 'inB'].forEach(function (i) { $(i).onchange = filtrer; });
  $('inP').onclick = function () { nb += 100; dessiner(); }; $('inX').onclick = exporter; $('inC').onclick = function () { creer(Object.keys(choix), this); };
  $('inT').onchange = function () { var on = this.checked; V.slice(0, nb).forEach(function (e) { if (!e.id) { if (on) choix[e[0]] = 1; else delete choix[e[0]]; } }); $('inL').querySelectorAll('[data-s]').forEach(function (x) { x.checked = on; }); compter(); };
  $('inL').addEventListener('change', function (ev) { var s = ev.target.dataset.s; if (!s) return; if (ev.target.checked) choix[s] = 1; else delete choix[s]; compter(); });
  $('inL').addEventListener('click', function (ev) { var b = ev.target.closest('[data-c]'); if (b) creer([b.dataset.c], b, true); });
  var avant = window.filterPartners; window.filterPartners = function () { avant.apply(this, arguments); suggerer(); };
  var cps = (new URLSearchParams(location.search).get('cps') || '').match(/\d{5}/g); if (cps) { $('inCp').value = cps.join(', '); $('inB').value = 'n'; }   // lien « Voir la liste » d'un secteur
  onglet(location.hash === '#insee'); lire('annuaire/index.json?v=1').then(function (i) { idx = i; titres(); }).catch(function () {});
})();
