/* Annuaire des entreprises des secteurs HECG (dossier annuaire/, un fichier par code postal).
   Source : base SIRENE de l'INSEE via l'Annuaire des entreprises (Licence Ouverte 2.0). Établissements ouverts avec au moins un salarié.
   Tenu à part de la feuille Partenariat : ces entreprises ne sont pas des partenaires et n'alourdissent pas le CRM.
   HecgAnnuaire.brancher(carte, { zone, connues, actions }) ajoute les points jaunes, affichés au choix de l'utilisateur. */
window.HecgAnnuaire = (function () {
  var ZOOM = 13, MAX = 6000;
  var EF = { '01': '1 ou 2 salariés', '02': '3 à 5 salariés', '03': '6 à 9 salariés', '11': '10 à 19 salariés', '12': '20 à 49 salariés', '21': '50 à 99 salariés', '22': '100 à 199 salariés', '31': '200 à 249 salariés', '32': '250 à 499 salariés', '41': '500 à 999 salariés', '42': '1 000 à 1 999 salariés', '51': '2 000 à 4 999 salariés', '52': '5 000 à 9 999 salariés', '53': '10 000 salariés ou plus' };
  var NAF = { '01': 'Agriculture', '02': 'Sylviculture', '03': 'Pêche', '08': 'Extraction', '10': 'Industrie alimentaire', '11': 'Boissons', '13': 'Textile', '14': 'Habillement', '15': 'Cuir et chaussure', '16': 'Travail du bois', '17': 'Papier et carton', '18': 'Imprimerie', '19': 'Raffinage', '20': 'Chimie', '21': 'Pharmacie', '22': 'Plastique et caoutchouc', '23': 'Matériaux', '24': 'Métallurgie', '25': 'Produits métalliques', '26': 'Électronique et informatique', '27': 'Équipements électriques', '28': 'Machines', '29': 'Automobile (fabrication)', '30': 'Matériels de transport', '31': 'Meubles', '32': 'Autres industries', '33': 'Réparation industrielle', '35': 'Énergie', '36': 'Eau', '37': 'Eaux usées', '38': 'Déchets', '39': 'Dépollution', '41': 'Construction de bâtiments', '42': 'Génie civil', '43': 'Travaux du bâtiment', '45': 'Commerce automobile', '46': 'Commerce de gros', '47': 'Commerce de détail', '49': 'Transport terrestre', '50': 'Transport maritime', '51': 'Transport aérien', '52': 'Logistique', '53': 'Poste et courrier', '55': 'Hébergement', '56': 'Restauration', '58': 'Édition', '59': 'Cinéma et audiovisuel', '60': 'Radio et télévision', '61': 'Télécommunications', '62': 'Services informatiques', '63': 'Services d’information', '64': 'Banque et holdings', '65': 'Assurance', '66': 'Services financiers et assurance', '68': 'Immobilier', '69': 'Juridique et comptabilité', '70': 'Conseil de gestion', '71': 'Architecture et ingénierie', '72': 'Recherche', '73': 'Publicité et études', '74': 'Autres services spécialisés', '75': 'Vétérinaire', '77': 'Location', '78': 'Emploi et intérim', '79': 'Voyage', '80': 'Sécurité', '81': 'Nettoyage et espaces verts', '82': 'Services administratifs', '84': 'Administration publique', '85': 'Enseignement', '86': 'Santé', '87': 'Hébergement médico-social', '88': 'Action sociale', '90': 'Arts et spectacle', '91': 'Culture', '92': 'Jeux', '93': 'Sport et loisirs', '94': 'Associations', '95': 'Réparation', '96': 'Services à la personne', '97': 'Emploi à domicile', '99': 'Organismes internationaux' };
  // Familles proposées au filtre ; la première correspond aux métiers préparés chez HECG
  var FAM = [['cpta', 'Cabinets comptables', /^69\.?20/], ['gest', 'Gestion, conseil, finance, immobilier', /^(64|65|66|68|69|70|78|82)/], ['com', 'Commerce', /^(45|46|47)/], ['btp', 'Bâtiment', /^(41|42|43)/], ['ind', 'Industrie et énergie', /^(0[1-9]|[1-3]\d)/], ['num', 'Informatique et communication', /^(58|59|6[0-3]|7[1-4])/], ['trans', 'Transport et logistique', /^(49|5[0-3])/], ['resto', 'Hôtels et restaurants', /^(55|56)/], ['pub', 'Public, santé, enseignement', /^8[4-8]/]];
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function norm(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, ' ').trim(); }
  function activite(n) { return /^69\.?20/.test(n) ? 'Cabinet comptable' : NAF[String(n).slice(0, 2)] || 'Activité non précisée'; }

  function brancher(carte, o) {
    var index = null, blocs = {}, calque = L.layerGroup(), connues = o.connues || {}, mem = {}, minuterie = 0, tour = 0, filtre = o.filtre || function () { return {}; };
    try { mem = JSON.parse(localStorage.getItem('hecg_annuaire') || '{}') || {}; } catch (e) {}
    // Sous les points bleus et orange : les partenaires restent toujours cliquables
    var volet = carte.createPane('annuaire'); volet.style.zIndex = 390;
    var toile = L.canvas({ pane: 'annuaire', padding: 0.3 });
    var z = o.zone;
    z.innerHTML = '<div class="flex flex-wrap items-center gap-2 p-3 rounded-xl border" style="background:#fefce8;border-color:#fde68a">' +
      '<label class="flex items-center gap-2 text-sm font-bold" style="color:#713f12;cursor:pointer"><input type="checkbox" class="w-4 h-4" data-a="on"><span style="width:12px;height:12px;border-radius:50%;background:#facc15;border:1px solid #a16207;display:inline-block"></span><span data-a="lib">Afficher les autres entreprises du secteur</span></label>' +
      '<select data-a="ef" aria-label="Taille" class="border border-gray-200 rounded-lg px-2 py-1 text-xs bg-white"><option value="">Toutes les tailles</option><option value="03">6 salariés et plus</option><option value="11">10 salariés et plus</option><option value="12">20 salariés et plus</option><option value="21">50 salariés et plus</option></select>' +
      '<select data-a="fam" aria-label="Activité" class="border border-gray-200 rounded-lg px-2 py-1 text-xs bg-white"><option value="">Toutes les activités</option>' + FAM.map(function (f) { return '<option value="' + f[0] + '">' + f[1] + '</option>'; }).join('') + '</select>' +
      '<span data-a="etat" role="status" class="text-xs" style="color:#713f12"></span></div>';
    var $ = function (k) { return z.querySelector('[data-a="' + k + '"]'); };
    $('ef').value = mem.ef || ''; $('fam').value = mem.fam || ''; $('on').checked = !!mem.on;
    function reglages() { var on = $('on').checked; $('ef').style.display = $('fam').style.display = on ? '' : 'none'; }
    function garder() { try { localStorage.setItem('hecg_annuaire', JSON.stringify({ on: $('on').checked, ef: $('ef').value, fam: $('fam').value })); } catch (e) {} reglages(); dessiner(); }
    ['on', 'ef', 'fam'].forEach(function (k) { $(k).onchange = garder; });
    function etat(t) { $('etat').textContent = t; }
    function lire(url) { return fetch(url).then(function (r) { if (!r.ok) throw new Error(r.status); return r.json(); }); }

    async function dessiner() {
      var moi = ++tour;
      if (!$('on').checked) { calque.remove(); etat(''); return; }
      calque.addTo(carte);
      try {
        if (!index) { etat('Chargement…'); index = await lire('annuaire/index.json?v=1'); $('lib').textContent = 'Afficher les autres entreprises du secteur (' + index.total.toLocaleString('fr-FR') + ')'; }
        if (moi !== tour) return;
        if (carte.getZoom() < ZOOM) { calque.clearLayers(); etat('Zoomez sur un quartier ou une commune pour voir les points jaunes.'); return; }
        var b = carte.getBounds().pad(0.05), cps = Object.keys(index.cp).filter(function (c) { var x = index.cp[c]; return b.intersects([[x[1], x[2]], [x[3], x[4]]]); });
        if (cps.some(function (c) { return !blocs[c]; })) etat('Chargement…');
        await Promise.all(cps.map(function (c) { return blocs[c] || lire('annuaire/' + c + '.json?v=' + index.maj).then(function (d) { d.forEach(function (e) { e.cp = c; e.n = norm(e[1] + ' ' + e[2] + ' ' + c + ' ' + e[3]); }); blocs[c] = d; }); }));
        if (moi !== tour) return;
        var ef = $('ef').value, fam = (FAM.find(function (f) { return f[0] === $('fam').value; }) || [])[2], F = filtre(), mots = F.texte ? norm(F.texte).split(' ') : [], cp = F.cp || '', pts = {}, n = 0;
        cps.forEach(function (c) {
          if (cp && c.indexOf(cp) !== 0) return;
          blocs[c].forEach(function (e) {
            if (!b.contains([e[4], e[5]]) || (ef && e[7] < ef) || (fam && !fam.test(e[6])) || connues[e[0]] || connues[norm(e[1]) + '|' + c]) return;
            if (mots.length && !mots.every(function (m) { return e.n.indexOf(m) !== -1; })) return;
            var k = e[4] + '|' + e[5]; (pts[k] = pts[k] || []).push(e); n++;
          });
        });
        calque.clearLayers();
        var K = Object.keys(pts), trop = n > MAX && K.length > MAX;
        K.slice(0, MAX).forEach(function (k) {
          var l = pts[k];
          L.circleMarker([l[0][4], l[0][5]], { renderer: toile, pane: 'annuaire', radius: l.length > 1 ? 6.5 : 4.5, weight: 1, color: '#a16207', fillColor: '#facc15', fillOpacity: 0.95 }).on('click', function () { L.popup({ maxHeight: 300 }).setLatLng([l[0][4], l[0][5]]).setContent(bulle(l)).openOn(carte); }).addTo(calque);   // bulle indépendante du point : elle reste ouverte quand la carte se recentre
        });
        etat(trop ? 'Zoomez davantage pour tout voir.' : n ? n.toLocaleString('fr-FR') + ' entreprise' + (n > 1 ? 's' : '') + ' dans la zone affichée' : 'Aucune entreprise ici avec ces filtres.');
      } catch (e) { if (moi === tour) etat('Annuaire indisponible. Déplacez la carte pour réessayer.'); }
    }
    function bulle(l) {
      var d = document.createElement('div'); d.style.minWidth = '210px';
      d.innerHTML = (l.length > 1 ? '<div style="color:#713f12;font-weight:700;margin-bottom:6px">' + l.length + ' entreprises à cette adresse</div>' : '') + l.slice(0, 40).map(function (e, i) {
        return '<div style="padding:6px 0;' + (i ? 'border-top:1px solid #e5e7eb' : '') + '"><div style="font-weight:800;color:#1A4E8A;font-size:14px">' + esc(e[1]) + '</div><div style="color:#374151">' + esc(e[2]) + (e[2] ? ', ' : '') + e.cp + ' ' + esc(e[3]) + '</div><div style="color:#374151">' + esc(activite(e[6])) + ', ' + (EF[e[7]] || '') + '</div><div style="color:#6b7280;font-size:11px">SIRET ' + e[0].replace(/^(\d{3})(\d{3})(\d{3})/, '$1 $2 $3 ') + '</div>' +
          '<div style="display:flex;flex-wrap:wrap;gap:4px 12px;margin-top:3px"><a target="_blank" rel="noopener" style="font-weight:700;color:#c2410c" href="https://www.google.com/maps/dir/?api=1&destination=' + e[4] + ',' + e[5] + '">Itinéraire</a>' + (o.actions || []).map(function (a, j) { return '<a href="#" data-e="' + i + '" data-j="' + j + '" style="font-weight:700;color:#1A4E8A">' + esc(a[0]) + '</a>'; }).join('') + '</div></div>';
      }).join('');
      d.addEventListener('click', function (ev) { var a = ev.target.closest('[data-j]'); if (!a) return; ev.preventDefault(); var e = l[+a.dataset.e]; o.actions[+a.dataset.j][1]({ siret: e[0], nom: e[1], adresse: e[2], cp: e.cp, ville: e[3], activite: activite(e[6]) }); });
      return d;
    }
    function plusTard() { clearTimeout(minuterie); minuterie = setTimeout(dessiner, 250); }
    carte.on('moveend', plusTard); reglages(); dessiner();
    return { rafraichir: plusTard, points: function () { return calque.getLayers().length; } };
  }
  return { brancher: brancher, norm: norm, esc: esc, activite: activite, effectifs: EF, familles: FAM };
})();
