/* Carte des entreprises : partenaires HECG (bleu, orange = alternants en cours), autres entreprises des secteurs (jaune, annuaire.js)
   et itinéraire de démarchage des cabinets comptables. Partagée par le dossier étudiant et la page Entreprises.
   HecgCarte.monter(zone, { api, params, actions, fiche, garder, intro, but, conseils }) :
   params() = données jointes aux appels, actions() = liens des points jaunes, fiche(e) = liens ajoutés aux bulles, garder(e) = filtre de la page. */
window.HecgCarte = (function () {
  let _opt = { api: null, params: () => ({}) };
  let _annuaire = null, _carteEnts = [], _carteMap = null, _carteCalque = null, _carteMarq = [];
  function _carteEsc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
  function _carteNorm(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, ' ').trim(); }
  function _carteLeaflet() {
      if (window.L) return Promise.resolve();
      return new Promise((ok, ko) => {
          const css = document.createElement('link'); css.rel = 'stylesheet'; css.href = 'https://unpkg.com/leaflet@1.9.4/dist/leaflet.css'; document.head.appendChild(css);
          const js = document.createElement('script'); js.src = 'https://unpkg.com/leaflet@1.9.4/dist/leaflet.js'; js.onload = ok; js.onerror = ko; document.head.appendChild(js);
      });
  }
  function _carteAnnuaireJs() {
      if (window.HecgAnnuaire) return Promise.resolve();
      return new Promise((ok, ko) => { const j = document.createElement('script'); j.src = 'annuaire.js?v=2'; j.onload = ok; j.onerror = ko; document.head.appendChild(j); });
  }
  // Points jaunes : entreprises des secteurs hors base HECG, affichées seulement si l'étudiant le souhaite
  function _carteAnnuaireBrancher() {
      if (!window.HecgAnnuaire) return;
      const connues = {};
      _carteEnts.forEach(e => { if (e.siret) connues[e.siret] = 1; if (e.cp) connues[HecgAnnuaire.norm(e.nom) + '|' + e.cp] = 1; });
      const actions = _opt.actions ? _opt.actions() : [];
      _annuaire = HecgAnnuaire.brancher(_carteMap, { zone: document.getElementById('carteAnnuaire'), connues, actions,
          filtre: () => ({ texte: document.getElementById('carteFiltreTexte').value, cp: String(document.getElementById('carteFiltreCp').value || '').replace(/\D/g, '') }) });
  }
  async function carteEntOuvrir() {
      const btn = document.getElementById('btnCarteEnt');
      const zone = document.getElementById('carteEntZone');
      if (_carteMap) { zone.classList.toggle('hidden'); btn.innerText = zone.classList.contains('hidden') ? 'Afficher la carte' : 'Masquer la carte'; if (!zone.classList.contains('hidden')) _carteMap.invalidateSize(); return; }
      btn.disabled = true; btn.innerText = '⏳ Chargement…';
      try {
          const [res] = await Promise.all([_opt.api(Object.assign({ action: 'getCarteEntreprises' }, _opt.params())), _carteLeaflet(), _carteAnnuaireJs().catch(() => {})]);
          if (!res || !res.success) throw new Error((res && res.message) || 'Erreur serveur');
          _carteEnts = res.data || [];
          zone.classList.remove('hidden');
          _carteMap = L.map('carteEntMap').setView([43.35, 5.45], 10);
          L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '© OpenStreetMap' }).addTo(_carteMap);
          _carteCalque = L.featureGroup().addTo(_carteMap);
          _carteEnts.forEach((e, i) => {
              if (!(e.lat && e.lon)) return;
              const alt = e.alternants > 0;
              const m = L.circleMarker([e.lat, e.lon], { radius: alt ? 8 : 6, weight: 2, color: alt ? '#C2410C' : '#1A4E8A',
                  fillColor: alt ? '#F26522' : '#3B82F6', fillOpacity: e.precise ? 0.85 : 0.25, dashArray: e.precise ? null : '3 3' });
              m.bindPopup(() => _cartePopup(e));
              _carteMarq[i] = m;
          });
          btn.innerText = 'Masquer la carte';
          carteEntFiltrer(true);
          _carteAnnuaireBrancher();
      } catch (e) {
          alert('Impossible de charger la carte : ' + e.message);
          btn.innerText = 'Afficher la carte';
      }
      btn.disabled = false;
  }
  function _carteAdresse(e) { return [e.adresse, e.complement, [e.cp, e.ville].filter(Boolean).join(' ')].filter(Boolean).join(', '); }
  function _cartePopup(e) {
      const n = e.alternants || 0;
      const txtAlt = n ? `🎓 <b>${n}</b> alternant${n > 1 ? 's' : ''} HECG en cours` : 'Aucun alternant HECG actuellement';
      const itin = 'https://www.google.com/maps/dir/?api=1&destination=' + encodeURIComponent(e.lat && e.lon ? e.lat + ',' + e.lon : _carteAdresse(e));
      return `<div style="min-width:200px"><div style="font-weight:900;color:#1A4E8A;font-size:14px">${_carteEsc(e.nom)}</div>
          <div style="margin:4px 0;color:#374151">📍 ${_carteEsc(_carteAdresse(e))}</div>
          ${e.precise ? '' : '<div style="color:#B45309;font-size:11px">Position approximative (adresse à préciser)</div>'}
          <div style="margin:4px 0">${txtAlt}</div>
          <a href="${itin}" target="_blank" rel="noopener" style="font-weight:700;color:#F26522">🧭 Itinéraire</a>${_opt.fiche ? _opt.fiche(e) : ''}</div>`;
  }
  function carteEntFiltrer(ajuster) {
      if (!_carteMap) return;
      if (_annuaire) _annuaire.rafraichir();
      const t = _carteNorm(document.getElementById('carteFiltreTexte').value);
      const cp = String(document.getElementById('carteFiltreCp').value || '').replace(/\D/g, '');
      const avecAlt = document.getElementById('carteFiltreAlt').checked;
      const mots = t ? t.split(' ') : [];
      _carteCalque.clearLayers();
      const vis = [];
      _carteEnts.forEach((e, i) => {
          if (_opt.garder && !_opt.garder(e)) return;
          if (cp && !String(e.cp || '').startsWith(cp)) return;
          if (avecAlt && !(e.alternants > 0)) return;
          if (mots.length) { const h = _carteNorm(e.nom + ' ' + _carteAdresse(e)); if (!mots.every(w => h.includes(w))) return; }
          vis.push(i);
          if (_carteMarq[i]) _carteCalque.addLayer(_carteMarq[i]);
      });
      const nbAlt = vis.reduce((s, i) => s + (_carteEnts[i].alternants || 0), 0);
      const horsCarte = vis.filter(i => !_carteMarq[i]).length;
      document.getElementById('carteEntCompteur').innerText = vis.length + ' entreprise' + (vis.length > 1 ? 's' : '') + ' · ' + nbAlt + ' alternant' + (nbAlt > 1 ? 's' : '') + ' HECG en cours' + (horsCarte ? ' · ' + horsCarte + ' sans position sur la carte' : '');
      const liste = document.getElementById('carteEntListe');
      liste.innerHTML = vis.slice(0, 300).map(i => {
          const e = _carteEnts[i], n = e.alternants || 0;
          return `<div onclick="carteEntVoir(${i})" class="p-3 rounded-xl border ${n ? 'border-orange-200 bg-orange-50' : 'border-gray-100 bg-gray-50'} ${_carteMarq[i] ? 'cursor-pointer hover:shadow' : 'opacity-80'}">
              <div class="font-black text-sm text-[#1A4E8A]">${_carteEsc(e.nom)}</div>
              <div class="text-xs text-gray-600">📍 ${_carteEsc(_carteAdresse(e))}</div>
              <div class="text-[11px] font-bold ${n ? 'text-orange-700' : 'text-gray-400'}">${n ? '🎓 ' + n + ' alternant' + (n > 1 ? 's' : '') + ' HECG en cours' : 'Aucun alternant HECG actuellement'}${_carteMarq[i] ? '' : ' · pas de position'}</div></div>`;
      }).join('') + (vis.length > 300 ? '<p class="text-xs text-gray-400 text-center py-2">… affinez le filtre pour voir les autres</p>' : '')
        || '<p class="text-sm text-gray-400 italic text-center py-6">Aucune entreprise ne correspond à ce filtre.</p>';
      const b = _carteCalque.getBounds();
      if ((ajuster !== false) && b.isValid() && (t || cp || avecAlt || ajuster === true)) _carteMap.fitBounds(b.pad(0.1), { maxZoom: 15 });
  }
  // ── Itinéraire de démarchage : départ = code postal, N cabinets les plus proches, ordre le plus court ──
  let _itiCalque = null;
  function _itiKm(a, b) { const R = 6371, r = x => x * Math.PI / 180, x = Math.sin(r(b[0] - a[0]) / 2) ** 2 + Math.cos(r(a[0])) * Math.cos(r(b[0])) * Math.sin(r(b[1] - a[1]) / 2) ** 2; return 2 * R * Math.asin(Math.sqrt(x)); }
  function _itiOrdre(dep, pts) {   // plus proche voisin puis amélioration 2-opt (chemin ouvert depuis le départ)
      const reste = pts.slice(), route = []; let cur = dep;
      while (reste.length) { let bi = 0; reste.forEach((p, i) => { if (_itiKm(cur, p.pos) < _itiKm(cur, reste[bi].pos)) bi = i; }); cur = reste[bi].pos; route.push(reste.splice(bi, 1)[0]); }
      const lon = r => r.reduce((s, p, i) => s + _itiKm(i ? r[i - 1].pos : dep, p.pos), 0);
      let mieux = true;
      while (mieux) { mieux = false;
          for (let i = 0; i < route.length - 1; i++) for (let k = i + 1; k < route.length; k++) {
              const essai = route.slice(0, i).concat(route.slice(i, k + 1).reverse(), route.slice(k + 1));
              if (lon(essai) + 1e-9 < lon(route)) { route.splice(0, route.length, ...essai); mieux = true; }
          } }
      return { route, km: lon(route) };
  }
  async function itineraireCalculer() {
      const out = document.getElementById('itiResultat');
      const cp = String(document.getElementById('itiCp').value || '').replace(/\D/g, '');
      if (cp.length !== 5) { out.innerHTML = '<p class="text-sm text-red-600 font-bold">Saisissez un code postal à 5 chiffres.</p>'; return; }
      const nb = +document.getElementById('itiNb').value, mode = document.getElementById('itiMode').value, sansHecg = document.getElementById('itiSansHecg').checked;
      const ordreSeul = document.getElementById('itiOrdreSeul').checked;
      out.innerHTML = '<p class="text-sm text-gray-500">Recherche des cabinets comptables autour de ' + cp + '…</p>';
      // Point de départ : géocodage du code postal (Géoplateforme IGN), sinon centre des cabinets de ce code postal
      let dep = null;
      try {
          const j = await fetch('https://data.geopf.fr/geocodage/search?q=' + cp + '&postcode=' + cp + '&limit=1').then(r => r.json());
          const f = j.features && j.features[0]; if (f && f.properties.postcode === cp) dep = [f.geometry.coordinates[1], f.geometry.coordinates[0]];
      } catch (e) {}
      if (!dep) { const memeCp = _carteEnts.filter(e => String(e.cp) === cp && e.lat && e.lon); if (memeCp.length) dep = [memeCp.reduce((s, e) => s + +e.lat, 0) / memeCp.length, memeCp.reduce((s, e) => s + +e.lon, 0) / memeCp.length]; }
      if (!dep) { out.innerHTML = '<p class="text-sm text-red-600 font-bold">Code postal introuvable.</p>'; return; }
      // Cabinets candidats : registre officiel SIRENE (code 69.20Z) autour du départ, interrogé en direct,
      // + cabinets déjà dans la base HECG. Fusion par nom + code postal (pour reprendre les alternants HECG).
      const rayMax = { walking: 3, transit: 8, driving: 15 }[mode];
      const nrm = t => _carteNorm(t).replace(/\b(sarl|sas|sasu|eurl|selarl|selas|scp|cabinet|expertise|experts?|comptables?|et|de|du|des|la|le|les)\b/g, ' ').replace(/\s+/g, ' ').trim();
      const base = {}; _carteEnts.forEach(e => { if (e.cp) base[nrm(e.nom) + '|' + e.cp] = e; });
      const cand = {}, titre = t => String(t || '').toLowerCase().replace(/(^|[\s\-'’])([a-zà-ÿ])/g, (m, a, b) => a + b.toUpperCase());
      _carteEnts.forEach(e => { if (e.cabinet && e.lat && e.lon && e.precise !== false) cand[nrm(e.nom) + '|' + e.cp] = e; });
      const vus = new Set();
      const assez = () => Object.values(cand).filter(e => (!ordreSeul || e.ordre) && !(sansHecg && e.alternants > 0) && _itiKm(dep, [+e.lat, +e.lon]) <= rayMax).length >= nb * 2;
      try {
        // Rayon élargi progressivement (le registre ne trie pas par distance) jusqu'à avoir assez de cabinets
        for (const rayon of [0.5, 1, 2, 4, 8, 15].filter(r => r <= rayMax)) {
          for (let page = 1, total = 1; page <= Math.min(total, 12); page++) {
              let j = null;
              for (let essai = 0; essai < 3 && !j; essai++) { const r = await fetch(`https://recherche-entreprises.api.gouv.fr/near_point?lat=${dep[0]}&long=${dep[1]}&radius=${rayon}&activite_principale=69.20Z&per_page=25&page=${page}`); if (r.ok) j = await r.json(); else await new Promise(o => setTimeout(o, 700)); }
              if (!j) break; total = j.total_pages || 1;
              (j.results || []).forEach(u => { if (u.etat_administratif !== 'A') return; (u.matching_etablissements || []).forEach(x => {
                  if (x.etat_administratif !== 'A' || !x.latitude || vus.has(x.siret) || String(x.activite_principale || '').replace('.', '').slice(0, 4) !== '6920') return;
                  vus.add(x.siret);
                  const nom = titre((x.liste_enseignes || [])[0] || x.nom_commercial || u.nom_raison_sociale || u.nom_complet).replace(/\s*\(.*$/, '');
                  const cpx = x.code_postal || '', brut = String(x.adresse || ''), k = nrm(nom) + '|' + cpx;
                  const ordre = (x.liste_idcc || []).concat((u.complements || {}).liste_idcc || []).some(v => String(v).replace(/^0+/, '') === '787');
                  const connu = base[k] || cand[k];
                  cand[k] = Object.assign({ nom, adresse: titre(cpx && brut.indexOf(' ' + cpx) > 0 ? brut.slice(0, brut.lastIndexOf(' ' + cpx)) : brut), cp: cpx,
                      ville: titre(x.libelle_commune), lat: +x.latitude, lon: +x.longitude, precise: true, alternants: 0, cabinet: true }, connu || {}, { ordre: ordre || !!(connu && connu.ordre) });
              }); });
              await new Promise(o => setTimeout(o, 120));
          }
          if (assez()) break;
        }
      } catch (e) { /* registre indisponible : on garde les cabinets de la base */ }
      const cabs = Object.values(cand).map(e => ({ e, pos: [+e.lat, +e.lon] })).filter(c => c.e.lat && c.e.lon && !(sansHecg && c.e.alternants > 0) && !(ordreSeul && !c.e.ordre));
      if (!cabs.length) { out.innerHTML = '<p class="text-sm text-gray-500">Aucun cabinet comptable trouvé autour de ' + cp + (ordreSeul ? ' parmi les cabinets inscrits à l\'Ordre' : '') + '. Essayez le mode « en voiture » (rayon plus large).</p>'; return; }
      out.innerHTML = '<p class="text-sm text-gray-500">Calcul de l\'itinéraire…</p>';
      const poids = c => _itiKm(dep, c.pos) * (c.e.ordre ? 1 : 2);   // cabinets inscrits à l'Ordre privilégiés
      const proches = cabs.sort((a, b) => poids(a) - poids(b)).slice(0, nb);
      const { route, km } = _itiOrdre(dep, proches);
      const vitesse = { walking: 4.5, transit: 14, driving: 22 }[mode], detour = 1.3;
      const minutes = Math.round(km * detour / vitesse * 60 + route.length * 10);
      const fmtH = m => m >= 60 ? Math.floor(m / 60) + ' h ' + String(m % 60).padStart(2, '0') : m + ' min';
      // Carte : tracé et numéros
      if (_itiCalque) _itiCalque.remove();
      _itiCalque = L.featureGroup().addTo(_carteMap);
      L.polyline([dep].concat(route.map(c => c.pos)), { color: '#15803D', weight: 4, opacity: .75, dashArray: mode === 'walking' ? '6 6' : null }).addTo(_itiCalque);
      L.circleMarker(dep, { radius: 9, color: '#1A4E8A', fillColor: '#fff', fillOpacity: 1, weight: 3 }).bindTooltip('Départ ' + cp).addTo(_itiCalque);
      route.forEach((c, n) => L.marker(c.pos, { icon: L.divIcon({ className: '', html: `<div style="background:${c.e.ordre ? '#15803D' : '#1A4E8A'};color:#fff;border-radius:50%;width:24px;height:24px;display:flex;align-items:center;justify-content:center;font:800 12px sans-serif;border:2px solid #fff;box-shadow:0 1px 4px rgba(0,0,0,.4)">${n + 1}</div>`, iconSize: [24, 24], iconAnchor: [12, 12] }) }).bindPopup(_cartePopup(c.e)).addTo(_itiCalque));
      _carteMap.fitBounds(_itiCalque.getBounds().pad(0.15));
      // Liens Google Maps (9 étapes max par lien ; en transports en commun, un lien par trajet)
      const ll = p => p[0].toFixed(6) + ',' + p[1].toFixed(6);
      let liens = '';
      if (mode === 'transit') {
          liens = route.map((c, n) => `<a target="_blank" rel="noopener" class="text-green-800 underline font-bold" href="https://www.google.com/maps/dir/?api=1&travelmode=transit&origin=${ll(n ? route[n - 1].pos : dep)}&destination=${ll(c.pos)}">trajet ${n + 1}</a>`).join(' · ');
      } else {
          const pts = [dep].concat(route.map(c => c.pos)), morceaux = [];
          for (let a = 0; a < pts.length - 1; a += 9) morceaux.push(pts.slice(a, Math.min(a + 10, pts.length)));
          liens = morceaux.map((m, k) => `<a target="_blank" rel="noopener" class="text-green-800 underline font-bold" href="https://www.google.com/maps/dir/?api=1&travelmode=${mode}&origin=${ll(m[0])}&destination=${ll(m[m.length - 1])}${m.length > 2 ? '&waypoints=' + m.slice(1, -1).map(ll).join('%7C') : ''}">${morceaux.length > 1 ? 'partie ' + (k + 1) : 'ouvrir l\'itinéraire complet'}</a>`).join(' · ');
      }
      const lib = { walking: 'à pied', transit: 'en transports en commun', driving: 'en voiture' }[mode];
      out.innerHTML = `<div class="bg-white rounded-xl border border-green-200 p-3">
          <div class="font-black text-green-900">${route.length} cabinets · environ ${(km * detour).toFixed(1).replace('.', ',')} km ${lib} · ${fmtH(minutes)} avec 10 min par visite</div>
          <div class="text-xs mt-1">Google Maps : ${liens}</div>
          <ol class="mt-2 space-y-1">${route.map((c, n) => `<li class="text-sm"><span class="inline-block w-5 font-black ${c.e.ordre ? 'text-green-700' : 'text-[#1A4E8A]'}">${n + 1}.</span><b class="${c.e.ordre ? 'text-green-800' : ''}">${_carteEsc(c.e.nom)}</b>${c.e.ordre ? ' <span class="text-[10px] font-black bg-green-100 text-green-800 rounded px-1">Ordre des experts-comptables</span>' : ''} — ${_carteEsc(_carteAdresse(c.e))}${c.e.alternants > 0 ? ' <span class="text-orange-600 font-bold text-xs">(déjà un alternant HECG)</span>' : ''} <span class="text-gray-400 text-xs">· ${_itiKm(n ? route[n - 1].pos : dep, c.pos).toFixed(1).replace('.', ',')} km</span></li>`).join('')}</ol>
          <p class="text-[11px] text-gray-500 mt-2">${_opt.conseils || 'Conseils : imprimez plusieurs CV, présentez-vous à l\'accueil en demandant le responsable du cabinet, et notez chaque visite dans votre suivi des candidatures.'} Les distances sont estimées à vol d'oiseau majoré de 30 %. En vert : cabinets inscrits à l'Ordre des experts-comptables.</p>
          <button onclick="itineraireImprimer()" class="mt-2 text-xs font-black text-green-800 border border-green-300 rounded-lg px-3 py-1">Imprimer la feuille de route</button></div>`;
      window._itiDernier = { cp, route, km: km * detour, lib, minutes: fmtH(minutes) };
      _opt.api(Object.assign({ action: 'itineraireCabinets', cp, nb: route.length, mode: lib, km: (km * detour).toFixed(1) }, _opt.params())).catch(() => {});
  }
  function itineraireImprimer() {
      const d = window._itiDernier; if (!d) return;
      const w = window.open('', '_blank');
      w.document.write(`<html><head><meta charset="utf-8"><title>Feuille de route</title></head><body style="font-family:Arial,sans-serif;padding:24px">
          <h2 style="color:#1A4E8A">Feuille de route — démarchage des cabinets comptables</h2>
          <p>Départ : ${d.cp} · ${d.route.length} cabinets · environ ${d.km.toFixed(1).replace('.', ',')} km ${d.lib} · ${d.minutes}</p>
          <table style="border-collapse:collapse;width:100%">${d.route.map((c, n) => `<tr><td style="border:1px solid #ccc;padding:6px;width:30px"><b>${n + 1}</b></td><td style="border:1px solid #ccc;padding:6px"><b>${_carteEsc(c.e.nom)}</b>${c.e.ordre ? ' <i>(Ordre des experts-comptables)</i>' : ''}<br>${_carteEsc(_carteAdresse(c.e))}</td><td style="border:1px solid #ccc;padding:6px;width:220px">Visité le : ……… Résultat : ………………</td></tr>`).join('')}</table>
          <script>window.print()<\/script></body></html>`);
      w.document.close();
  }
  function carteEntVoir(i) {
      const m = _carteMarq[i];
      if (!m) return;
      _carteMap.setView(m.getLatLng(), 16);
      m.openPopup();
      document.getElementById('carteEntMap').scrollIntoView({ behavior: 'smooth', block: 'center' });
  }

  function monter(zone, o) {
    _opt = Object.assign(_opt, o);
    zone.innerHTML = `<div class="flex flex-wrap justify-between items-center gap-3 mb-4 border-b pb-3">
    <div>
        <h3 class="text-xl font-black text-gray-800">🗺️ Carte des entreprises partenaires</h3>
        <p class="text-xs text-gray-500 mt-1">Toutes les entreprises de la base HECG, avec le nombre d'alternants qu'elles accueillent actuellement. ${_opt.intro || 'Préparez aussi votre itinéraire de démarchage à partir d\'un code postal.'}</p>
    </div>
    <button id="btnCarteEnt" onclick="carteEntOuvrir()" class="bg-[#1A4E8A] text-white px-4 py-2 rounded-xl font-black text-sm hover:opacity-90">Afficher la carte</button>
</div>
<div id="carteEntZone" class="hidden">
    <div class="grid grid-cols-1 md:grid-cols-4 gap-2 mb-3">
        <input id="carteFiltreTexte" oninput="carteEntFiltrer()" type="search" placeholder="Adresse, rue, ville ou entreprise…" class="md:col-span-2 border border-gray-200 rounded-xl px-3 py-2 text-sm">
        <input id="carteFiltreCp" oninput="carteEntFiltrer()" type="search" inputmode="numeric" placeholder="Code postal (ex. 13008 ou 130)" class="border border-gray-200 rounded-xl px-3 py-2 text-sm">
        <label class="flex items-center gap-2 text-sm font-semibold text-gray-600 px-2"><input id="carteFiltreAlt" type="checkbox" onchange="carteEntFiltrer()" class="w-4 h-4"> Avec alternants HECG</label>
    </div>
    <div id="carteAnnuaire" class="mb-3 no-da"></div>
    <p id="carteEntCompteur" class="text-xs font-bold text-gray-500 mb-2"></p>
    <div class="grid grid-cols-1 lg:grid-cols-3 gap-4">
        <div id="carteEntMap" class="lg:col-span-2 rounded-2xl border border-gray-200 z-0" style="height:480px"></div>
        <div id="carteEntListe" class="custom-scrollbar overflow-y-auto space-y-2 pr-1" style="max-height:480px"></div>
    </div>
    <p class="text-[10px] text-gray-400 mt-2">● plein : adresse vérifiée · ○ pointillé : position approximative (commune) · orange = au moins un alternant HECG en cours · jaune = autre entreprise du secteur avec au moins un salarié, sans lien avec HECG (source : INSEE, base SIRENE)</p>

    <!-- Itinéraire de démarchage des cabinets comptables -->
    <div class="mt-5 p-4 rounded-2xl border border-green-200 bg-green-50/60">
        <div class="font-black text-green-800">Itinéraire de démarchage</div>
        <p class="text-xs text-green-900/70 mb-3">Tapez votre code postal de départ : nous choisissons les cabinets comptables les plus proches, en privilégiant ceux inscrits à l'Ordre des experts-comptables (en vert), et l'ordre de visite le plus court${_opt.but || ' pour déposer votre CV'}.</p>
        <div class="flex flex-wrap gap-2 items-center">
            <input id="itiCp" inputmode="numeric" maxlength="5" placeholder="Code postal (ex. 13006)" class="border border-gray-200 rounded-xl px-3 py-2 text-sm w-44" onkeydown="if(event.key==='Enter')itineraireCalculer()">
            <select id="itiNb" class="border border-gray-200 rounded-xl px-3 py-2 text-sm"><option value="5">5 cabinets</option><option value="8" selected>8 cabinets</option><option value="10">10 cabinets</option><option value="12">12 cabinets</option></select>
            <select id="itiMode" class="border border-gray-200 rounded-xl px-3 py-2 text-sm"><option value="walking">À pied</option><option value="transit">Transports en commun</option><option value="driving">En voiture</option></select>
            <label class="flex items-center gap-2 text-xs font-semibold text-gray-600"><input id="itiSansHecg" type="checkbox" class="w-4 h-4"> Éviter les cabinets qui ont déjà un alternant HECG</label>
            <label class="flex items-center gap-2 text-xs font-semibold text-gray-600"><input id="itiOrdreSeul" type="checkbox" class="w-4 h-4"> Uniquement les cabinets inscrits à l'Ordre</label>
            <button onclick="itineraireCalculer()" class="bg-green-700 text-white px-4 py-2 rounded-xl font-black text-sm hover:opacity-90">Proposer un itinéraire</button>
        </div>
        <div id="itiResultat" class="mt-3"></div>
    </div>
</div>`;
  }
  Object.assign(window, { carteEntOuvrir, carteEntFiltrer, carteEntVoir, itineraireCalculer, itineraireImprimer });   // appelées par les boutons
  return { monter, ouvrir: carteEntOuvrir, filtrer: () => carteEntFiltrer(true), prete: () => !!_carteMap, reafficher: () => { _carteMap.invalidateSize(); carteEntFiltrer(true); } };
})();
