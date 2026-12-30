/* Dossier étudiant — zone « Admission et suivi » (questionnaire, note, entretien, fiche) et types de notes
   du carnet d'échange. Affiché au responsable de l'étudiant et à ses suppléants quand les saisies sont ouvertes (contrôle côté serveur, inde.gs). */
(function () {
  var u = {}; try { u = JSON.parse(localStorage.getItem('user') || '{}') || {}; } catch (e) {}
  var ouv = {}; try { ouv = JSON.parse(localStorage.getItem('hecg_inde') || '{}') || {}; } catch (e) {}
  if (String(u.email || '').toLowerCase() !== 'm.mokhtari@hecg.fr' && !(ouv.saisie && ouv.m === u.email)) return;
  var id = new URLSearchParams(location.search).get('id'); if (!id) return;
  var D = null, esc = function (v) { return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };
  var fr = function (d) { return d ? d.slice(8, 10) + '/' + d.slice(5, 7) + '/' + d.slice(0, 4) : ''; }, $ = function (i) { return document.getElementById(i); };
  var auj = function () { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); };
  function api(action, d) { d.action = action; d.idEtu = id; return apiPost(d); }
  var I = 'class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm bg-white"', L = 'class="block text-xs font-bold text-slate-500 mb-1"';

  // ── Carnet d'échange : type de note ──
  function carnet() {
    var z = $('zoneSaisieNote'); if (!z || $('indeType')) return;
    var b = document.createElement('div'); b.className = 'flex flex-wrap gap-2 items-center px-2 pt-1';
    b.innerHTML = '<select id="indeType" aria-label="Type de note" class="border border-slate-300 rounded-lg px-2 py-1 text-xs font-bold bg-white"><option value="">Note simple</option><option value="📞 Rendez-vous de suivi">Rendez-vous de suivi</option><option value="🏢 Visite en entreprise">Visite en entreprise</option></select><input id="indeTypeDate" type="date" aria-label="Date" class="hidden border border-slate-300 rounded-lg px-2 py-1 text-xs bg-white"><span id="indeVisA" class="hidden text-xs text-slate-600">Pour être comptée, la visite doit aussi être « Honorée » dans Vie scolaire › Suivi des RDV.</span>';
    z.insertBefore(b, z.firstChild);
    var d = $('indeTypeDate'); d.max = auj(); d.value = auj();
    $('indeType').onchange = function () { d.classList.toggle('hidden', !this.value); $('indeVisA').classList.toggle('hidden', !/Visite/.test(this.value)); };
    var origine = window.addNote;
    window.addNote = function () {
      var t = $('indeType').value, n = $('noteTexte');
      if (!t) return origine.apply(this, arguments);
      if (!d.value || d.value > auj()) { alert('Indiquez la date du rendez-vous (aujourd’hui au plus tard).'); return; }
      n.value = t + ' du ' + fr(d.value) + (n.value.trim() ? ' — ' + n.value.trim() : '');
      $('indeType').value = ''; d.classList.add('hidden'); $('indeVisA').classList.add('hidden');
      return origine.apply(this, arguments);
    };
  }

  // ── Admission et suivi ──
  function carte() {
    var g = $('gedEtuSection'); if (!g || $('indeCarte')) return;
    var c = document.createElement('div'); c.id = 'indeCarte'; c.className = 'bg-white p-8 rounded-[2rem] shadow-sm border border-gray-100';
    g.parentNode.insertBefore(c, g); c.innerHTML = '<p class="text-sm text-slate-500">Chargement de l’admission et du suivi…</p>'; charger();
  }
  function charger() { return api('getInde', { op: 'dossier' }).then(function (r) { if (r && /portefeuille/.test(r.message || '')) { $('indeCarte').remove(); return; }   // étudiant d'un collègue : pas de zone
    if (!r || !r.success) { $('indeCarte').innerHTML = '<p class="text-sm text-red-700">' + esc(r && r.message) + '</p>'; return; } D = r; rendre(); }); }
  function rendre() {
    var s = D.s, f = s.fichiers || [], noms = {}; D.equipe.forEach(function (m) { noms[m.ref] = m.nom; });
    var ok = function (v, t) { return '<span class="inline-block px-2 py-1 rounded-lg text-xs font-bold ' + (v ? 'bg-green-100 text-green-800' : 'bg-slate-100 text-slate-600') + '">' + (v ? '✓ ' : '') + t + '</span>'; };
    var cv = function (v, t) { return '<span class="font-bold ' + (v ? 'text-green-700' : 'text-red-700') + '">' + t + ' : ' + (v ? 'présent' : 'manquant') + '</span>'; };
    $('indeCarte').innerHTML = '<div class="flex flex-wrap justify-between items-center gap-3 mb-4 border-b pb-3"><h3 class="text-xl font-black text-gray-800">Admission et suivi</h3></div>'
      + '<div class="flex flex-wrap gap-2 mb-5">' + ok(f.length, 'Questionnaire passé') + ok(s.note !== undefined && s.note !== '', 'Corrigé et noté') + ok(s.fiche && s.fiche.etat === 'faite', 'Fiche de positionnement') + ok(s.entretien, 'Rendez-vous physique') + '</div>'
      + '<div class="grid grid-cols-1 md:grid-cols-2 gap-6"><div><p ' + L + '>Questionnaire d’admission</p>'
      + (f.map(function (x, i) { return '<div class="flex items-center justify-between gap-2 border-b border-slate-100 py-2 text-sm"><button type="button" data-ouvrir="' + i + '" class="text-left font-bold text-[#1A4E8A] hover:underline break-all">' + esc(x.nom) + '</button><span class="flex items-center gap-2 shrink-0 text-xs text-slate-500">' + fr(x.le) + '<button type="button" data-suppr="' + i + '" class="text-red-700 font-bold">Retirer</button></span></div>'; }).join('') || '<p class="text-sm text-slate-500 py-2">Aucun fichier déposé.</p>')
      + '<label class="inline-block mt-3 px-4 py-2 rounded-lg border border-[#1A4E8A] text-[#1A4E8A] text-sm font-bold cursor-pointer hover:bg-blue-50"><span id="indeUpT">Ajouter des fichiers</span><input id="indeUp" type="file" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,image/*" class="hidden"></label>'
      + '<div class="grid grid-cols-2 gap-3 mt-5"><div><label ' + L + ' for="indeNote">Note obtenue</label><input id="indeNote" inputmode="decimal" ' + I + ' value="' + esc(s.note === undefined ? '' : String(s.note).replace('.', ',')) + '"></div><div><label ' + L + ' for="indeSur">Sur</label><input id="indeSur" type="number" min="1" ' + I + ' value="' + esc(s.sur || D.noteSur) + '"></div></div>'
      + (s.notePar && s.note !== '' ? '<p class="text-xs text-slate-500 mt-1">Saisie par ' + esc(s.notePar) + ' le ' + fr(s.noteLe) + '</p>' : '') + '</div>'
      + '<div><div class="grid grid-cols-2 gap-3"><div><label ' + L + ' for="indeEnt">Rendez-vous physique réalisé le</label><input id="indeEnt" type="date" max="' + auj() + '" ' + I + ' value="' + esc(s.entretien || '') + '"></div><div><label ' + L + ' for="indeEntPar">Réalisé par</label><select id="indeEntPar" ' + I + '><option value="">Moi</option>' + D.equipe.map(function (m) { return '<option' + (m.nom === s.entretienPar ? ' selected' : '') + '>' + esc(m.nom) + '</option>'; }).join('') + '</select></div></div>'
      + '<label ' + L + ' style="margin-top:14px" for="indeFiche">Fiche de positionnement' + (/^https:/.test(D.ficheUrl) ? ' — <a class="text-[#1A4E8A] underline" target="_blank" href="' + esc(D.ficheUrl) + '">ouvrir</a>' : '') + '</label><select id="indeFiche" ' + I + '><option value="">Selon le réglage général</option><option value="faite"' + (s.fiche && s.fiche.etat === 'faite' ? ' selected' : '') + '>Faite et validée</option><option value="afaire"' + (s.fiche && s.fiche.etat === 'afaire' ? ' selected' : '') + '>À faire</option></select>'
      + '<label ' + L + ' style="margin-top:14px" for="indeResp">Responsable</label><select id="indeResp" ' + I + '><option value="">Selon la classe (' + esc(noms[D.respAuto] || D.respAuto || 'aucun') + ')</option>' + D.equipe.map(function (m) { return '<option value="' + esc(m.ref) + '"' + (m.ref === s.resp ? ' selected' : '') + '>' + esc(m.nom) + '</option>'; }).join('') + '</select>'
      + '<label ' + L + ' style="margin-top:14px" for="indePres">Présentation du CRM faite le</label><input id="indePres" type="date" max="' + auj() + '" ' + I + ' value="' + esc(s.presCrm || '') + '">'
      + '<p class="text-sm mt-4">CV ' + cv(D.cvCrm, 'CRM') + ' · ' + cv(D.cvSite, 'CVthèque') + (D.cvVieux ? ' (à actualiser)' : '') + '</p>'
      + '<label class="flex items-center gap-2 text-sm mt-4"><input id="indeDisp" type="checkbox"' + (s.dispense ? ' checked' : '') + '> Ne pas compter cet étudiant dans le pilotage</label><input id="indeMotif" aria-label="Motif" placeholder="Motif" ' + I + ' style="margin-top:8px;' + (s.dispense ? '' : 'display:none') + '" value="' + esc(s.motifDispense || '') + '"></div></div>'
      + '<div class="flex items-center gap-4 mt-6"><button type="button" id="indeSave" class="bg-[#1A4E8A] text-white px-6 py-2 rounded-xl font-black text-sm">Enregistrer</button><span id="indeMsg" role="status" class="text-sm font-bold"></span></div>';
    $('indeSave').onclick = sauver; $('indeUp').onchange = deposer; $('indeDisp').onchange = function () { $('indeMotif').style.display = this.checked ? '' : 'none'; };
    $('indeCarte').querySelectorAll('[data-ouvrir]').forEach(function (b) { b.onclick = function () { ouvrir(f[+b.dataset.ouvrir]); }; });
    $('indeCarte').querySelectorAll('[data-suppr]').forEach(function (b) { b.onclick = function () { if (b.dataset.sur) retirer(f[+b.dataset.suppr]); else { b.dataset.sur = 1; b.textContent = 'Confirmer'; } }; });
  }
  function dire(t, ok) { var m = $('indeMsg'); if (m) { m.textContent = t; m.style.color = ok ? '#166534' : '#b91c1c'; } }
  // Garde les saisies non enregistrées quand la carte est redessinée après un dépôt de fichier
  function champs() { var o = {}; ['indeNote', 'indeSur', 'indeEnt', 'indeEntPar', 'indeFiche', 'indeResp', 'indePres', 'indeMotif'].forEach(function (k) { o[k] = $(k).value; }); o.d = $('indeDisp').checked; return o; }
  function remettre(o) { Object.keys(o).forEach(function (k) { if (k !== 'd') $(k).value = o[k]; }); $('indeDisp').checked = o.d; $('indeMotif').style.display = o.d ? '' : 'none'; }
  function sauver() {
    var b = $('indeSave'); b.disabled = true; dire('Enregistrement…', true);
    api('inde', { op: 'dossierSauver', donnees: JSON.stringify({ note: $('indeNote').value.trim(), sur: $('indeSur').value, entretien: $('indeEnt').value, entretienPar: $('indeEntPar').value, fiche: $('indeFiche').value, resp: $('indeResp').value, presCrm: $('indePres').value, dispense: $('indeDisp').checked, motifDispense: $('indeMotif').value }) })
      .then(function (r) { b.disabled = false; if (!r.success) return dire(r.message, false); D.s = r.s; rendre(); dire('Enregistré.', true); });
  }
  function deposer() {
    var l = Array.prototype.slice.call($('indeUp').files), n = l.length, i = 0, err = []; if (!n) return; $('indeUp').disabled = true;
    (function suite() {
      var f = l.shift();
      if (!f) { var o = champs(); rendre(); remettre(o); dire(err.length ? err.join(' ') : n + (n > 1 ? ' fichiers ajoutés.' : ' fichier ajouté.'), !err.length); return; }
      $('indeUpT').textContent = 'Envoi ' + (++i) + ' sur ' + n + '…';
      if (f.size > 20e6) { err.push('« ' + f.name + ' » dépasse 20 Mo.'); return suite(); }
      var r = new FileReader(); r.onerror = function () { err.push('« ' + f.name + ' » illisible.'); suite(); };
      r.onload = function () { api('inde', { op: 'upload', fileName: f.name, mimeType: f.type || 'application/octet-stream', base64Data: String(r.result).split(',')[1] }).then(function (x) { if (x.success) D.s.fichiers = x.s.fichiers; else err.push('« ' + f.name + ' » : ' + x.message); suite(); }); };
      r.readAsDataURL(f);
    })();
  }
  function ouvrir(f) {
    var w = window.open('', '_blank'); dire('Ouverture de « ' + f.nom + ' »…', true);
    api('getInde', { op: 'fichier', fichier: f.id }).then(function (r) {
      if (!r.success) { if (w) w.close(); return dire(r.message, false); }
      var b = atob(r.b64), a = new Uint8Array(b.length); for (var i = 0; i < b.length; i++) a[i] = b.charCodeAt(i);
      var vis = /^(application\/pdf|image\/(png|jpe?g|webp|gif))$/.test(r.type), url = URL.createObjectURL(new Blob([a], { type: vis ? r.type : 'application/octet-stream' }));
      if (vis && w) w.location = url; else { if (w) w.close(); var l = document.createElement('a'); l.href = url; l.download = r.nom; l.click(); }
      dire('', true);
    });
  }
  function retirer(f) { api('inde', { op: 'fichierSuppr', fichier: f.id }).then(function (r) { if (!r.success) return dire(r.message, false); var o = champs(); D.s.fichiers = r.s.fichiers; rendre(); remettre(o); dire('Fichier retiré.', true); }); }

  function lancer() { carnet(); carte(); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', lancer); else lancer();
})();
